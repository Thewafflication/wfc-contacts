VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ContactFolder"
Option Explicit

' The files of one address book in the Windows Contacts folder, where everybody
' sees them and may change them. The book keeps a copy of each card as it was
' last seen; Look compares the two and takes over what was done to the files,
' and PutOut writes a card that the program changed. docs/design.md has the
' rules.

Public Trouble As String        ' "", "folder" (it is not there) or "many"
Public CountMoved As Long       ' contacts of 0.2 that got their first file just now
Public CountMissing As Long     ' files that are gone, when Trouble is "many"
Public CountUnreadable As Long  ' files that no card could be read from
Public CountDue As Long         ' contacts whose file could not be written

Private book As ContactBook
Private root As String
Private statePath As String     ' files.txt
Private folderName As String    ' below root
Private ownName As Boolean      ' the folder has the name that we gave it
Private links As Collection     ' the Ids of contacts by the names of their files
Private others As Collection    ' name, stamp and UID of files that are no contact of their own
Private lines As Long
Private round_ As Long
Private asking As Boolean       ' many were gone, and the user has not decided yet
Private checked As Boolean      ' the copies were compared with files.txt
Private gone As Collection      ' entries whose files are missing
Private rewritten As Boolean    ' CardsIn gave another text than the file has

Private Const ListMark As String = "*"

Private Sub Class_Initialize()
    Set links = New Collection
    Set others = New Collection
    Set gone = New Collection
End Sub

Public Sub Attach(ByVal owner As ContactBook, ByVal stateFolder As String, ByVal above As String)
    Dim line_ As Variant, parts() As String, entry As ContactEntry
    Set book = owner
    root = above
    statePath = PathJoin(stateFolder, "files.txt")
    For Each line_ In Split(ReadFileText(statePath), vbLf)
        parts = Split(line_, vbTab)
        If UBound(parts) = 6 Then
            If parts(6) = "." Then
                lines = lines + 1
                Select Case parts(0)
                    Case "="
                        folderName = parts(1)
                        ownName = parts(2) = "1"
                    Case "+"
                        Set entry = book.EntryOf(parts(1))
                        If Not entry Is Nothing Then
                            Unlink entry
                            entry.FileName = parts(2)
                            entry.FileStamp = parts(3)
                            entry.CardStamp = parts(4)
                            entry.FileOwnName = parts(5) = "1"
                            Link entry
                        End If
                    Case "-"
                        Set entry = book.EntryOf(parts(1))
                        If Not entry Is Nothing Then Unlink entry: entry.FileName = ""
                    Case ListMark
                        SetOther parts(1), parts(2), parts(3)
                    Case "?"
                        asking = parts(1) = "1"
                    Case "/"
                        SetOther parts(1), "", ""
                End Select
            End If
        End If
    Next
    If folderName = "" Then CountMoved = book.Visible().Count
    For Each entry In book.Visible()
        If entry.FileName <> "" Then If LinkOf(entry.FileName) <> entry.Item.Id Then entry.FileName = entry.FileName & "?"
    Next
    If lines > links.Count * 2 + others.Count + 200 Then Compact
End Sub

' "" when it was not made yet.
Public Property Get Path() As String
    If folderName <> "" Then Path = PathJoin(root, folderName)
End Property

Public Property Get Place() As String
    Place = PathJoin(root, IIf(folderName = "", SafeFileName(book.Name, 60, "Contacts"), folderName))
End Property

Public Property Get FileOf(ByVal entry As ContactEntry) As String
    If folderName <> "" And entry.FileName <> "" Then FileOf = PathJoin(Path, entry.FileName)
End Property

' The contact that a file of this folder is.
Public Function EntryNamed(ByVal name As String) As ContactEntry
    Set EntryNamed = book.EntryOf(LinkOf(name))
End Function

' What the user should know, or "".
Public Property Get TroubleText() As String
    If Trouble = "folder" Then
        TroubleText = "the folder " & Place & " is not there"
    ElseIf Trouble = "many" Then
        TroubleText = CountMissing & " files are gone from " & Path
    ElseIf CountDue > 0 Then
        TroubleText = CountDue & " files cannot be written in " & Path
    ElseIf CountUnreadable > 0 Then
        TroubleText = CountUnreadable & " files without a whole card in " & Path
    End If
End Property

' ----- files.txt: the last line for each name counts

Private Sub Note(ByVal text As String)
    AppendFileText statePath, text
    lines = lines + 1
End Sub

Private Function LineOf(ByVal kind As String, ByVal a As String, Optional ByVal b As String, Optional ByVal c As String, _
        Optional ByVal d As String, Optional ByVal e As String) As String
    LineOf = Join(Array(kind, a, b, c, d, e, "."), vbTab) & vbLf
End Function

Private Function EntryLine(ByVal entry As ContactEntry) As String
    EntryLine = LineOf("+", entry.Item.Id, entry.FileName, entry.FileStamp, entry.CardStamp, IIf(entry.FileOwnName, "1", "0"))
End Function

Private Sub Compact()
    Dim entry As ContactEntry, out As New WfcDavBuffer, bytes() As Byte, one As Variant, parts() As String
    out.Add LineOf("=", folderName, IIf(ownName, "1", "0"))
    If asking Then out.Add LineOf("?", "1")
    For Each entry In book.Visible()
        If entry.FileName <> "" Then out.Add EntryLine(entry)
    Next
    For Each one In others
        parts = Split(one, vbTab)
        out.Add LineOf(ListMark, parts(0), parts(1), parts(2))
    Next
    bytes = out.Bytes()
    If WriteFileBytes(statePath, bytes, out.Size) Then lines = links.Count + others.Count + 1
End Sub

Private Sub Link(ByVal entry As ContactEntry)
    On Error Resume Next
    links.Remove "n" & entry.FileName
    links.Add entry.Item.Id, "n" & entry.FileName
End Sub

' (Another contact may have the name by now.)
Private Sub Unlink(ByVal entry As ContactEntry)
    If entry.FileName <> "" Then If LinkOf(entry.FileName) = entry.Item.Id Then links.Remove "n" & entry.FileName
End Sub

Private Function LinkOf(ByVal name As String) As String
    On Error Resume Next
    LinkOf = links("n" & name)
End Function

' A file that is left alone until it changes: a second copy of a contact, or one
' with several cards. With the UID "!" it is to be deleted.
Private Sub SetOther(ByVal name As String, ByVal stamp As String, ByVal uid As String)
    On Error Resume Next
    others.Remove "n" & name
    If stamp <> "" Then others.Add name & vbTab & stamp & vbTab & uid, "n" & name
End Sub

Private Sub NoteOther(ByVal name As String, ByVal stamp As String, ByVal uid As String)
    If stamp = "" And OtherOf(name) = "" Then Exit Sub
    SetOther name, stamp, uid
    If stamp = "" Then Note LineOf("/", name) Else Note LineOf(ListMark, name, stamp, Replace(uid, vbTab, " "))
End Sub

Private Function TextAt(ByVal all As Collection, ByVal key As String) As String
    On Error Resume Next
    TextAt = all(key)
End Function

Private Function OtherOf(ByVal name As String) As String
    On Error Resume Next
    OtherOf = others("n" & name)
End Function

' ----- The folder itself

' Whether the folder is there and is ours. It finds one that was renamed.
Private Function Ready() As Boolean
    Dim name As Variant, entry As ContactEntry
    If folderName = "" Then Ready = MakeIt(): Exit Function
    If FolderThere(Path) Then
        If OwnerOf(Path) = book.Id Then Ready = True: Exit Function
        If OwnerOf(Path) = "" Then
            ' (Somebody deleted desktop.ini. It is ours when a file of ours is there.)
            For Each entry In book.Visible()
                If entry.FileName <> "" Then If FileThere(PathJoin(Path, entry.FileName)) Then Style: Ready = True: Exit Function
            Next
        End If
    End If
    For Each name In FolderNames(root)
        If Right$(name, 1) = "\" Then
            If OwnerOf(PathJoin(root, name)) = book.Id Then
                folderName = Left$(name, Len(name) - 1)
                ownName = False
                Note LineOf("=", folderName, "0")
                Ready = True
                Exit Function
            End If
        End If
    Next
End Function

' Makes the folder under a name that nobody else uses there.
Private Function MakeIt() As Boolean
    Dim base As String, name As String, i As Long, path_ As String
    If Not MakeFolder(root) Then Exit Function
    base = SafeFileName(book.Name, 60, "Contacts")
    For i = 1 To 999
        name = base & IIf(i = 1, "", " (" & i & ")")
        path_ = PathJoin(root, name)
        ' (That of a move that was interrupted is ours already.)
        If OwnerOf(path_) = book.Id Then Exit For
        If Not FolderThere(path_) And Not FileThere(path_) Then Exit For
        If FolderThere(path_) Then If IsBare(path_) Then Exit For
    Next
    If Not MakeFolder(path_) Then Exit Function
    folderName = name
    ownName = True
    If Not Style() Then folderName = "": Exit Function
    Note LineOf("=", folderName, "1")
    MakeIt = True
End Function

Private Function IsBare(ByVal path_ As String) As Boolean
    Dim name As Variant
    For Each name In FolderNames(path_)
        If InStr("|folder.ico|folder.ico.new|desktop.ini.new|", "|" & LCase$(name) & "|") = 0 Then Exit Function
    Next
    IsBare = True
End Function

' Icon and description for Explorer. The icon lies in the folder, so it stays
' when the program is moved or removed. True when desktop.ini was written.
Private Function Style() As Boolean
    Dim icon() As Byte, bytes() As Byte, text As String, path_ As String
    path_ = Path
    On Error Resume Next
    If Not FileThere(PathJoin(path_, "folder.ico")) Then
        icon = LoadResData("FOLDER", "ICONS")
        If Err.Number = 0 Then WriteFileBytes PathJoin(path_, "folder.ico"), icon, UBound(icon) + 1
    End If
    On Error GoTo 0
    SetAttributes PathJoin(path_, "folder.ico"), 2
    text = ChrW$(&HFEFF) & "[.ShellClassInfo]" & vbCrLf & "IconResource=folder.ico,0" & vbCrLf & _
        "InfoTip=Address book " & Replace(Replace(book.Name, vbCr, " "), vbLf, " ") & _
        " of WFC Contacts. Each file is one contact: what you change or delete here changes there too." & vbCrLf & _
        "[WFC Contacts]" & vbCrLf & "AddressBook=" & book.Id & vbCrLf
    bytes = text
    Style = WriteFileBytes(PathJoin(path_, "desktop.ini"), bytes, UBound(bytes) + 1)
    SetAttributes PathJoin(path_, "desktop.ini"), 2 Or 4
    ' (Explorer reads desktop.ini only in a folder that is marked so.)
    SetAttributes path_, 1
    TellExplorer path_
End Function

' After the book got another name: the folder too, when it still has ours.
Public Sub Follow()
    Dim base As String, name As String, i As Long
    If folderName = "" Or Trouble = "folder" Then Exit Sub
    If Not Ready() Then Exit Sub
    base = SafeFileName(book.Name, 60, "Contacts")
    If ownName And Not IsNumbered(folderName, base) Then
        For i = 1 To 999
            name = base & IIf(i = 1, "", " (" & i & ")")
            If Not FolderThere(PathJoin(root, name)) And Not FileThere(PathJoin(root, name)) Then Exit For
        Next
        If Not MoveFile(Path, PathJoin(root, name)) Then Exit Sub
        folderName = name
        Note LineOf("=", folderName, "1")
        Style
    End If
End Sub

' "Ann", "Ann (2)" ... for the base "Ann".
Private Function IsNumbered(ByVal name As String, ByVal base As String) As Boolean
    Dim rest As String
    If Left$(name, Len(base)) <> base Then Exit Function
    rest = Mid$(name, Len(base) + 1)
    IsNumbered = rest = "" Or rest Like " (#)" Or rest Like " (##)" Or rest Like " (###)"
End Function

' ----- From the program to the files

' Writes the file of a contact as the book has it now. What cannot be written
' stays due for the next Look.
Public Function PutOut(ByVal entry As ContactEntry) As Boolean
    Dim text As String, bytes() As Byte, size As Long, back() As Byte, sizeBack As Long, base As String, name As String, path_ As String, i As Long
    entry.Due = True
    If Trouble = "folder" Then Exit Function
    If Trouble = "many" Then If IsGone(entry) Then Exit Function
    If folderName = "" Then If Not MakeIt() Then Trouble = "folder": Exit Function
    If Not ReadFileBytes(book.CardFile(entry), bytes, size) Or size = 0 Then Exit Function
    base = BaseName(entry)
    If Right$(entry.FileName, 1) = "?" Then entry.FileName = ""
    If entry.FileName = "" Then
        entry.FileName = FreeName(base)
        entry.FileOwnName = True
        entry.FileStamp = ""
    ElseIf entry.FileOwnName And Not IsNumbered(Left$(entry.FileName, Len(entry.FileName) - 4), base) Then
        name = base & ".vcf"
        ' (Only other capitals: that name is free for it.)
        If LCase$(name) <> LCase$(entry.FileName) Then name = FreeName(base)
        If MoveFile(PathJoin(Path, entry.FileName), PathJoin(Path, name)) Then Unlink entry: entry.FileName = name
    End If
    path_ = PathJoin(Path, entry.FileName)
    If entry.FileStamp <> "" Then
        If StampOf(path_) <> entry.FileStamp And FileThere(path_) Then
            ' (Changed this very moment: keep what was there.)
            If ReadFileBytes(path_, back, sizeBack) Then If Not SameBytes(bytes, size, back, sizeBack) Then book.PutTextAside entry.Item.Id & "-file", back, sizeBack
        End If
    End If
    If Not WriteFileBytes(path_, bytes, size) Then
        If Not FolderThere(Path) Then Trouble = "folder"
        Exit Function
    End If
    ' Only what came back whole counts as written.
    If Not ReadFileBytes(path_, back, sizeBack) Then Exit Function
    If Not SameBytes(bytes, size, back, sizeBack) Then Exit Function
    Record entry, StampOf(path_)
    PutOut = True
End Function

Private Sub Record(ByVal entry As ContactEntry, ByVal stamp As String)
    entry.FileStamp = stamp
    entry.CardStamp = StampOf(book.CardFile(entry))
    entry.Due = False
    entry.Seen = round_
    NoteOther entry.FileName, "", ""
    Link entry
    Note EntryLine(entry)
End Sub

Private Function SameBytes(a() As Byte, ByVal sizeA As Long, b() As Byte, ByVal sizeB As Long) As Boolean
    Dim i As Long
    If sizeA <> sizeB Then Exit Function
    For i = 0 To sizeA - 1
        If a(i) <> b(i) Then Exit Function
    Next
    SameBytes = True
End Function

' The name of a contact as a file name. (A path of Windows has at most 259
' letters, and ours must still get a number and the ending .vcf.new.)
Private Function BaseName(ByVal entry As ContactEntry) As String
    Dim most As Long
    most = 259 - Len(Path) - 1 - 14
    If most > 100 Then most = 100
    If most < 8 Then most = 8
    BaseName = SafeFileName(entry.Name, most, "Contact")
End Function

Private Function FreeName(ByVal base As String) As String
    Dim i As Long
    Do
        i = i + 1
        FreeName = base & IIf(i = 1, "", " (" & i & ")") & ".vcf"
        If LinkOf(FreeName) = "" And OtherOf(FreeName) = "" Then
            If Not FileThere(PathJoin(Path, FreeName)) And Not FolderThere(PathJoin(Path, FreeName)) Then Exit Do
        End If
    Loop
End Function

' The program has deleted a contact: its file goes too.
Public Sub TakeAway(ByVal entry As ContactEntry)
    Dim path_ As String, bytes() As Byte, size As Long, stamp As String
    If entry.FileName = "" Then Exit Sub
    If LinkOf(entry.FileName) <> entry.Item.Id Then entry.FileName = "": Exit Sub
    Unlink entry
    Note LineOf("-", entry.Item.Id)
    path_ = PathJoin(Path, entry.FileName)
    stamp = StampOf(path_)
    If stamp <> "" And stamp <> entry.FileStamp Then
        If ReadFileBytes(path_, bytes, size) Then book.PutTextAside entry.Item.Id & "-file", bytes, size
    End If
    If stamp = "" And FolderThere(Path) Then
    ElseIf stamp = "" Then
        ' The folder is not there now. When it comes back the file must go.
        NoteOther entry.FileName, entry.FileStamp, "!"
    ElseIf Not RemoveFile(path_) Then
        NoteOther entry.FileName, stamp, "!"
    End If
    entry.FileName = ""
    entry.FileStamp = ""
End Sub

' The book leaves the program. Files that are not ours stay, with the folder.
Public Sub TakeAllAway()
    Dim entry As ContactEntry, name As Variant, left_ As Long
    If folderName = "" Then Exit Sub
    If Not Ready() Then Exit Sub
    For Each entry In book.Visible()
        TakeAway entry
    Next
    For Each name In FolderNames(Path)
        If LCase$(name) <> "desktop.ini" And LCase$(name) <> "folder.ico" Then left_ = left_ + 1
    Next
    RemoveFile PathJoin(Path, "desktop.ini")
    RemoveFile PathJoin(Path, "folder.ico")
    SetAttributes Path, 16
    If left_ = 0 Then RemoveFolder Path
    TellExplorer root
End Sub

' ----- From the files to the program

' 0 when there is no whole card in it, which also happens while it is written.
Private Function CardsIn(ByVal path_ As String, cards As Collection, text As String) As Long
    Dim bytes() As Byte, size As Long, problems As Collection, at As Long, tail As String
    Set cards = New Collection
    text = ""
    If Not ReadFileBytes(path_, bytes, size) Then Exit Function
    If size < 20 Or size > 20000000 Then Exit Function
    at = IIf(size > 200, size - 200, 0)
    tail = UCase$(Trim$(Replace(Replace(Replace(WesternText(bytes, at, size - at), vbCr, ""), vbLf, ""), vbTab, "")))
    If Right$(tail, 9) <> "END:VCARD" Then Exit Function
    Set cards = ReadCards(bytes, size, problems)
    CardsIn = cards.Count
    rewritten = False
    If cards.Count = 1 Then
        ' The text as it is, unless it had to be turned into vCard 4.0.
        text = Utf8Text(bytes, 0, size)
        If ReadsSame(text, cards(1)) Then Exit Function
        text = cards(1).Format()
        rewritten = True
    End If
End Function

Private Function ReadsSame(ByVal text As String, ByVal card As ContactCard) As Boolean
    If InStr(1, text, "VERSION:" & card.Version, vbTextCompare) = 0 Or InStr(text, ChrW$(&HFFFD)) > 0 Then Exit Function
    ' (Servers want each line to end with both.)
    ReadsSame = Left$(text, 11) = "BEGIN:VCARD" And InStr(Replace(text, vbCrLf, ""), vbLf) = 0
End Function

' Takes over a file that was changed just now, before the program writes or
' sends the contact. True when there was a change.
Public Function LookAt(ByVal entry As ContactEntry) As Boolean
    Dim stamp As String, cards As Collection, text As String
    If entry.FileName = "" Or entry.Due Or Trouble <> "" Then Exit Function
    stamp = StampOf(PathJoin(Path, entry.FileName))
    If stamp = "" Or stamp = entry.FileStamp Then Exit Function
    If CardsIn(PathJoin(Path, entry.FileName), cards, text) <> 1 Then Exit Function
    If cards(1).Uid <> "" And cards(1).Uid <> entry.Uid Then Exit Function
    LookAt = TakeOver(entry, cards(1), text, stamp)
End Function

' A card from the file of a contact. True when it says something new.
Private Function TakeOver(ByVal entry As ContactEntry, ByVal card As ContactCard, ByVal text As String, ByVal stamp As String) As Boolean
    Dim before As ContactCard, same As Boolean
    If card.Uid = "" And entry.Uid <> "" Then card.Uid = entry.Uid: text = card.Format()
    Set before = book.Card(entry)
    If Not before Is Nothing Then If before.Version = card.Version Then same = SameComponents(before.Component, card.Component)
    If same Then
        Record entry, stamp
    ElseIf book.ReadOnly Then
        ' (The server would not take it. The next PutOut keeps a copy.)
        PutOut entry
    Else
        book.TakeFile entry, card, text
        Record entry, stamp
        WriteBack entry, text
        TakeOver = True
    End If
End Function

' The file gets the card as the program keeps it, when that is another text:
' it had no UID, or was a vCard 2.1. The old file is kept aside.
Private Sub WriteBack(ByVal entry As ContactEntry, ByVal text As String)
    Dim bytes() As Byte, size As Long
    If Not ReadFileBytes(FileOf(entry), bytes, size) Then Exit Sub
    If Utf8Text(bytes, 0, size) = text Then Exit Sub
    If rewritten Then book.PutTextAside entry.Item.Id & "-file", bytes, size
    PutOut entry
End Sub

' Compares the folder with the book, and takes over what was changed, added,
' renamed or deleted there. The result is the number of contacts that changed.
Public Function Look() As Long
    Dim names() As String, stamps() As String, count As Long, i As Long, k As Variant, entry As ContactEntry, parts() As String
    Dim loose As New Collection, idle As New Collection, fresh As Boolean, total As Long, changes As Long, path_ As String, written As Long
    CountUnreadable = 0
    If Trouble = "folder" Then Trouble = ""
    If Not Ready() Then Trouble = "folder": Exit Function
    path_ = Path
    If Not ListFiles(path_, names, stamps, count) Then Trouble = "folder": Exit Function
    round_ = round_ + 1
    If Not checked Then CheckCopies
    For i = 0 To count - 1
        If LCase$(Right$(names(i), 4)) = ".vcf" Then
            Set entry = book.EntryOf(LinkOf(names(i)))
            If Not entry Is Nothing Then
                If entry.FileStamp = stamps(i) Then
                    entry.Seen = round_
                ElseIf LookAtFile(entry, stamps(i), changes) Then
                    entry.Seen = round_
                Else
                    loose.Add i
                End If
            ElseIf OtherOf(names(i)) <> "" Then
                parts = Split(OtherOf(names(i)), vbTab)
                If parts(1) <> stamps(i) Then
                    loose.Add i
                ElseIf parts(2) = "!" Then
                    If RemoveFile(PathJoin(path_, names(i))) Then NoteOther names(i), "", ""
                Else
                    idle.Add i
                End If
            Else
                loose.Add i
            End If
        End If
    Next
    For Each k In loose
        changes = changes + TakeLoose(names(k), stamps(k))
    Next
    ' The other copy of a contact whose own file is gone is its file now.
    For Each k In idle
        parts = Split(OtherOf(names(k)) & vbTab & vbTab, vbTab)
        Set entry = book.FindUid(parts(2))
        If Not entry Is Nothing Then If entry.FileName <> "" And entry.Seen <> round_ Then changes = changes + TakeLoose(names(k), stamps(k))
    Next
    Look = changes
    ' (Does the folder still stand? It may have gone while we looked.)
    If OwnerOf(path_) <> book.Id Then If Not Ready() Then Trouble = "folder": Exit Function
    Set gone = New Collection
    For Each entry In book.Visible()
        If entry.FileName <> "" Then
            total = total + 1
            If entry.Seen <> round_ Then
                gone.Add entry, entry.Item.Id
                If entry.Absent = 0 Then entry.Absent = Timer + 1
                If Abs(Timer + 1 - entry.Absent) < 0.8 Then fresh = True
            Else
                entry.Absent = 0
            End If
        End If
    Next
    If gone.Count = 0 Then
        Ask False
    ElseIf book.ReadOnly Then
        PutBack
    ElseIf asking Or gone.Count >= 10 Or gone.Count >= 2 And gone.Count * 2 >= total Then
        ' (Until all are back: some may still be on their way.)
        Ask True
    ElseIf Not fresh Then
        ' (Some programs save by deleting and writing anew: only when it stays away.)
        Look = changes + DeleteGone()
    End If
    CountMissing = gone.Count
    CountDue = 0
    For Each entry In book.Visible()
        If entry.FileName = "" Or entry.Due Then
            If Not entry.Item.Deleted And Not IsGone(entry) Then If Not PutOut(entry) Then CountDue = CountDue + 1
            written = written + 1
            If written Mod 10 = 0 Then
                TellProgress book.Name & ": Writing contact file " & written & "..."
                If LivelyFiles Then DoEvents
            End If
        End If
        If Trouble = "folder" Or StopFiles Then Exit For
    Next
End Function

Private Sub Ask(ByVal value As Boolean)
    If value <> asking Then Note LineOf("?", IIf(value, "1", "0"))
    asking = value
    Trouble = IIf(value, "many", "")
End Sub

' Whether files are missing of which the next Look will say more.
Public Property Get Waiting() As Boolean
    Waiting = gone.Count > 0 And Trouble = ""
End Property

Private Function IsGone(ByVal entry As ContactEntry) As Boolean
    Dim one As ContactEntry
    On Error Resume Next
    Set one = gone(entry.Item.Id)
    IsGone = Not one Is Nothing
End Function

' Once after the start: a copy that is not as it was written out (an older
' version of the program worked on it, or this one was stopped) is due.
Private Sub CheckCopies()
    Dim entry As ContactEntry, cards As Collection, text As String, stamp As String
    Dim names() As String, stamps() As String, count As Long, i As Long, same As New Collection, sure As Boolean
    checked = True
    ' (One listing is much faster than a question for each.)
    ListFiles book.CardsPath, names, stamps, count
    For i = 0 To count - 1
        same.Add stamps(i), "n" & names(i)
    Next
    For Each entry In book.Visible()
        If entry.FileName <> "" Then
            sure = TextAt(same, "n" & entry.Item.Id & ".vcf") = entry.CardStamp
            If Not sure Then sure = StampOf(book.CardFile(entry)) = entry.CardStamp
            If Not sure Then
                entry.Due = True
                stamp = StampOf(PathJoin(Path, entry.FileName))
                ' (Both changed: the user compares them.)
                If stamp <> "" And stamp <> entry.FileStamp Then
                    If CardsIn(PathJoin(Path, entry.FileName), cards, text) = 1 Then KeepBoth entry, cards(1), text, stamp
                End If
            End If
        End If
    Next
End Sub

' The file was changed, and so was the contact before that could be written out.
Private Sub KeepBoth(ByVal entry As ContactEntry, ByVal card As ContactCard, ByVal text As String, ByVal stamp As String)
    Dim mine As ContactCard
    If card.Uid <> "" And card.Uid <> entry.Uid Then Exit Sub
    Set mine = book.Card(entry)
    If Not mine Is Nothing And Not book.ReadOnly Then
        ConvertCard mine.Component, card.Version
        If Not SameComponents(mine.Component, card.Component) Then book.KeepText entry, text
    End If
    entry.FileStamp = stamp
End Sub

' The file of a contact was written by somebody. False when it is the card of
' another contact now.
Private Function LookAtFile(ByVal entry As ContactEntry, ByVal stamp As String, changes As Long) As Boolean
    Dim cards As Collection, text As String, card As ContactCard, mine As ContactCard
    LookAtFile = True
    If CardsIn(PathJoin(Path, entry.FileName), cards, text) = 0 Then CountUnreadable = CountUnreadable + 1: Exit Function
    If cards.Count = 1 Then
        If cards(1).Uid = "" Or cards(1).Uid = entry.Uid Then
            If entry.Due Then KeepBoth entry, cards(1), text, stamp: Exit Function
            If TakeOver(entry, cards(1), text, stamp) Then changes = changes + 1
            Exit Function
        End If
        LookAtFile = False
        Exit Function
    End If
    ' Cards were added to it: each gets a file, and this one its own again.
    For Each card In cards
        If card.Uid = entry.Uid And mine Is Nothing Then Set mine = card
    Next
    If mine Is Nothing Then LookAtFile = False: Exit Function
    If book.ReadOnly Then PutOut entry: Exit Function
    For Each card In cards
        If Not card Is mine Then changes = changes + TakeNew(card, card.Format())
    Next
    If TakeOver(entry, mine, mine.Format(), stamp) Then changes = changes + 1
    PutOut entry
End Function

' A card that no contact of the book is. 0 when it is there already.
Private Function TakeNew(ByVal card As ContactCard, ByVal text As String, Optional made As ContactEntry) As Long
    Dim entry As ContactEntry, before As ContactCard
    Set entry = book.FindUid(card.Uid)
    If Not entry Is Nothing Then
        If Not entry.Item.Deleted Then
            Set before = book.Card(entry)
            If Not before Is Nothing Then
                ConvertCard before.Component, card.Version
                If SameComponents(before.Component, card.Component) Then Exit Function
            End If
            card.Uid = NewUuid()
            text = card.Format()
            Set entry = Nothing
        End If
    End If
    If card.Uid = "" Then card.Uid = NewUuid(): text = card.Format()
    If entry Is Nothing Then
        Set made = book.AddFile(card, text)
    Else
        ' (Deleted in the program, and put there again.)
        book.TakeFile entry, card, text
        Set made = entry
    End If
    TakeNew = 1
End Function

' A file that no contact has: a new one, or one that was renamed.
Private Function TakeLoose(ByVal name As String, ByVal stamp As String) As Long
    Dim cards As Collection, text As String, entry As ContactEntry, card As ContactCard, file As String, had As String, one As ContactEntry
    file = PathJoin(Path, name)
    If CardsIn(file, cards, text) = 0 Then CountUnreadable = CountUnreadable + 1: Exit Function
    If cards.Count > 1 Then
        If Not book.ReadOnly Then
            For Each card In cards
                If book.FindUid(card.Uid) Is Nothing And book.Twin(card) Is Nothing Then TakeLoose = TakeLoose + TakeNew(card, card.Format())
            Next
        End If
        NoteOther name, stamp, ""
        Exit Function
    End If
    Set card = cards(1)
    Set entry = book.FindUid(card.Uid)
    If Not entry Is Nothing Then
        If Not entry.Item.Deleted And (entry.FileName = "" Or entry.Seen <> round_) Then
            ' Its own file is gone or was never written: this is it.
            Set one = book.EntryOf(LinkOf(name))
            If Not one Is Nothing Then Unlink one: If Not one Is entry Then one.FileName = name & "?": one.FileOwnName = True
            If entry.FileName <> name Then entry.FileOwnName = entry.FileName = "": Unlink entry
            entry.FileName = name
            entry.Due = False
            entry.Seen = round_
            entry.Absent = 0
            If TakeOver(entry, card, text, stamp) Then TakeLoose = 1
            Exit Function
        End If
    End If
    If book.ReadOnly Then NoteOther name, stamp, card.Uid: Exit Function
    had = card.Uid
    ' (The file of another contact, over which this card was written.)
    Set one = book.EntryOf(LinkOf(name))
    If Not one Is Nothing Then Unlink one: one.FileName = name & "?": one.FileOwnName = True
    Set entry = Nothing
    TakeLoose = TakeNew(card, text, entry)
    If entry Is Nothing Then
        NoteOther name, stamp, had
    Else
        entry.FileName = name
        entry.FileOwnName = False
        Record entry, stamp
        WriteBack entry, book.CardText(entry)
    End If
End Function

' ----- What the user decides

Private Function DeleteGone() As Long
    Dim entry As ContactEntry, all As Collection
    Set all = gone
    Set gone = New Collection
    For Each entry In all
        book.Delete entry
        DeleteGone = DeleteGone + 1
    Next
End Function

' The files were deleted on purpose: the contacts go too.
Public Function AcceptDeletion() As Long
    Look
    If Trouble <> "many" Then Exit Function
    Ask False
    AcceptDeletion = DeleteGone()
    CountMissing = 0
End Function

Private Sub PutBack()
    Dim entry As ContactEntry, all As Collection
    Set all = gone
    Set gone = New Collection
    Ask False
    For Each entry In all
        Unlink entry
        entry.FileStamp = ""
        entry.Absent = 0
        If Right$(entry.FileName, 1) = "?" Or entry.FileOwnName Then entry.FileName = ""
        PutOut entry
    Next
End Sub

' Writes all files again that are missing, and the folder when that is missing.
Public Function Restore() As Boolean
    Dim entry As ContactEntry
    If Not Ready() Then
        folderName = ""
        For Each entry In book.Visible()
            Unlink entry
            entry.FileName = ""
            entry.FileStamp = ""
        Next
        Set others = New Collection
        Set gone = New Collection
        Ask False
        If Not MakeIt() Then Trouble = "folder": Exit Function
        Compact
    End If
    Look
    If gone.Count > 0 Then PutBack
    Look
    Restore = Trouble = ""
End Function
