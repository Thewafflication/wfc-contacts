Attribute VB_Name = "Core"
Option Explicit

' Cards, books on the disk, and accounts against tests/server.py of WFC DAV:
' Core <folder for the data> [http address of the server]

Private work As String
Private server As String

Sub Main()
    Dim words() As String
    words = Split(Replace(Command$, """", ""), "|")
    work = words(0)
    TestNames
    TestFields
    TestLegacy
    TestConvert
    TestPhoto
    TestDayWithoutYear
    TestGroup
    TestDates
    TestMalformed
    TestBook
    TestJournal
    TestImport
    TestFind
    If UBound(words) > 0 Then
        server = words(1)
        TestSync "plain"
        TestSync "nosync"
        TestConflicts "plain"
        TestConflicts "nosync"
        TestOldVersion
        TestSecrets
    End If
    Report
End Sub

Private Function CardOf(ByVal text As String, Optional ByVal version As String = "4.0") As ContactCard
    Set CardOf = ReadCardText("BEGIN:VCARD" & vbCrLf & "VERSION:" & version & vbCrLf & Replace(text, "/n", vbCrLf) & vbCrLf & "END:VCARD" & vbCrLf)
End Function

' The lines between VERSION and END, with / between.
Private Function Body(ByVal card As ContactCard) As String
    Dim text As String
    text = Replace(card.Format(), vbCrLf & " ", "")
    Body = Replace(Mid$(text, 27, Len(text) - 27 - 12), vbCrLf, "/")
End Function

Private Sub TestNames()
    Dim card As ContactCard
    Set card = CardOf("N:Doe;Jane;Q.,Ann;Dr.;PhD;Maiden;Jr/nFN:Dr. Jane Doe/nX-A;B=c:1;2,3")
    Check "display name", card.DisplayName, "Dr. Jane Doe"
    Check "parts", card.NamePart(0) & "|" & card.NamePart(1) & "|" & card.NamePart(2), "Doe|Jane|Q., Ann"
    Check "from parts", card.NameFromParts(), "Dr. Jane Q., Ann Doe PhD"
    card.NamePart(1) = "Jane"
    Check "nothing changed, nothing rewritten", Body(card), "N:Doe;Jane;Q.,Ann;Dr.;PhD;Maiden;Jr/FN:Dr. Jane Doe/X-A;B=c:1;2,3"
    card.NamePart(0) = "Smith; Co"
    Check "one part changed", Body(card), "N:Smith\; Co;Jane;Q.,Ann;Dr.;PhD/FN:Dr. Jane Doe/X-A;B=c:1;2,3"
    Set card = CardOf("ORG:Acme\, Inc.;Sales;East/nFN:")
    Check "name of a company", card.DisplayName, "Acme, Inc."
    card.Department = "Buying"
    Check "third part stays", Body(card), "ORG:Acme\, Inc.;Buying;East/FN:"
    card.Department = ""
    card.Organization = ""
    Check "empty but for the third", Body(card), "ORG:;;East/FN:"
    Set card = New ContactCard
    card.CreateNew "4.0"
    card.NamePart(1) = ChrW$(&H416) & "enya"
    card.Finish False
    Check "new card", card.DisplayName & card.Version & Len(card.Uid), ChrW$(&H416) & "enya4.036"
    card.TextList("CATEGORIES") = "friends, a b ,, c"
    Check "list", card.Text("CATEGORIES") & "|" & card.TextList("CATEGORIES"), "friends,a b,c|friends, a b, c"
End Sub

Private Sub TestFields()
    Dim card As ContactCard, all As Collection, field As ContactField
    Set card = CardOf("TEL;TYPE=CELL;TYPE=VOICE:1/nTEL;VALUE=uri;TYPE=""work,fax"":tel:+1-2/nitem1.TEL:3/nitem1.X-ABLabel:_$!<Main>!$_/nEMAIL;PREF=1;X-Q=""a,b"":a@example.com", "4.0")
    Set all = card.Fields("TEL")
    Check "labels", all(1).Label & "|" & all(2).Label & "|" & all(3).Label, "mobile|work fax|main"
    Check "number", all(2).Text, "+1-2"
    card.SetFields "TEL", all
    Check "untouched", InStr(Body(card), "TEL;VALUE=uri;TYPE=""work,fax"":tel:+1-2/") > 0, True
    all(1).Text = "9"
    all(2).Label = "home"
    all(3).Text = ""
    Set field = New ContactField
    field.Text = "77"
    field.Label = "boat"
    all.Add field
    card.SetFields "TEL", all
    Check "changed", Body(card), "TEL;TYPE=CELL;TYPE=VOICE:9/TEL;VALUE=uri;TYPE=home:tel:+1-2/item1.TEL:77/EMAIL;PREF=1;X-Q=""a,b"":a@example.com/item1.X-ABLabel:boat"
    Check "own label", card.Fields("TEL")(3).Label, "boat"
    Set card = CardOf("ADR;TYPE=home;LABEL=""x"":;;1 Main St,Door 2;Town;;123;Land", "4.0")
    Set all = card.Fields("ADR")
    Check "address", all(1).Part(2) & "|" & all(1).Part(3), "1 Main St, Door 2|Town"
    all(1).Part(3) = "City; X"
    card.SetFields "ADR", all
    Check "address changed", Body(card), "ADR;TYPE=home:;;1 Main St,Door 2;City\; X;;123;Land"
    Set card = CardOf("URL:https://example.com/a,b;c", "3.0")
    Check "web address", card.Fields("URL")(1).Text, "https://example.com/a,b;c"
End Sub

Private Sub TestLegacy()
    Dim card As ContactCard
    Set card = CardOf("N;CHARSET=UTF-8;ENCODING=QUOTED-PRINTABLE:M=C3=BCller;J=C3=B6rg/nTEL;CELL;PREF:1/nADR;HOME;ENCODING=QUOTED-PRINTABLE:;;Main=0D=0A2;Town;;;/nPHOTO;JPEG;ENCODING=BASE64:/9j/4AAQ/nX-IRMC-N:z", "2.1")
    Check "2.1", Body(card), "N:M" & ChrW$(252) & "ller;J" & ChrW$(246) & "rg/TEL;TYPE=cell;PREF=1:1/ADR;TYPE=home:;;Main\n2;Town;;;/" & _
        "PHOTO:data:image/jpeg;base64,/9j/4AAQ/X-IRMC-N:z/FN:J" & ChrW$(246) & "rg M" & ChrW$(252) & "ller"
    Check "2.1 is 4.0 now", card.Version, "4.0"
End Sub

Private Sub TestConvert()
    Dim card As ContactCard, text As String
    text = "N:Doe;Jane;;;/nFN:Jane Doe/nTEL;TYPE=cell,pref:1/nEMAIL;TYPE=home:a@example.com/nBDAY:1985-04-12/nUID:11111111-2222-3333-4444-555555555555/n" & _
        "PHOTO;ENCODING=b;TYPE=PNG:iVBORw0K/nitem1.URL:https://example.com/a/nitem1.X-ABLabel:Boat/nX-ODD;P=1:a;b,c\,d/nX-ANNIVERSARY:2010-01-02/nGEO:1.5;2.5/nREV:2020-01-02T03:04:05Z"
    Set card = CardOf(text, "3.0")
    ConvertCard card.Component, "4.0"
    Check "to 4.0", Body(card), "N:Doe;Jane;;;/FN:Jane Doe/TEL;TYPE=cell;PREF=1:1/EMAIL;TYPE=home:a@example.com/BDAY:19850412/" & _
        "UID:urn:uuid:11111111-2222-3333-4444-555555555555/PHOTO:data:image/png;base64,iVBORw0K/item1.URL:https://example.com/a/item1.X-ABLabel:Boat/" & _
        "X-ODD;P=1:a;b,c\,d/ANNIVERSARY:20100102/GEO:geo:1.5,2.5/REV:20200102T030405Z"
    ConvertCard card.Component, "3.0"
    Check "and back", Body(card), Replace(text, "/n", "/")
    Set card = CardOf("FN:The Group/nKIND:group/nMEMBER:urn:uuid:11111111-2222-3333-4444-555555555555/nX-MINE:1")
    ConvertCard card.Component, "3.0"
    Check "group to 3.0", card.Kind & card.Members().Count & (InStr(card.Format(), "X-ADDRESSBOOKSERVER-MEMBER:urn:uuid:1") > 0), "group1True"
    ConvertCard card.Component, "4.0"
    Check "group back", card.Kind & card.Members()(1), "group11111111-2222-3333-4444-555555555555"
End Sub

Private Sub TestDayWithoutYear()
    Dim card As ContactCard
    Set card = CardOf("FN:A/nN:A;;;;/nBDAY:--0412")
    ConvertCard card.Component, "3.0"
    ConvertCard card.Component, "4.0"
    Check "birthday without a year", card.Text("BDAY"), "--0412"
End Sub

Private Sub TestPhoto()
    Dim card As ContactCard, bytes(0 To 99) As Byte, back() As Byte, size As Long, kind As String, version As Variant
    bytes(0) = &H89: bytes(1) = &H50: bytes(99) = 7
    For Each version In Array("3.0", "4.0")
        Set card = CardOf("FN:A", version)
        Check "no photo " & version, card.Photo(back, size, kind), False
        card.SetPhoto bytes, 100, "png"
        Set card = ReadCardText(card.Format())
        Check "photo " & version, card.Photo(back, size, kind) & kind & size & back(99), "Truepng1007"
    Next
    Set card = CardOf("FN:A/nPHOTO:https://example.com/a.jpg")
    Check "photo in the web", card.Photo(back, size, kind), False
End Sub

Private Sub TestGroup()
    Dim card As ContactCard
    Set card = CardOf("FN:G", "3.0")
    card.Kind = "group"
    card.AddMember "a"
    card.AddMember "a"
    card.AddMember "b"
    Check "members", card.Members().Count & card.Kind, "2group"
    card.RemoveMember "a"
    Check "member gone", card.Members().Count & card.Members()(1), "1b"
End Sub

Private Sub TestDates()
    Dim card As ContactCard
    Set card = CardOf("BDAY:--0412/nANNIVERSARY:20100102T000000Z")
    Check "no year", card.DateOf("BDAY"), "--04-12"
    Check "midnight", card.DateOf("ANNIVERSARY"), "2010-01-02"
    card.DateOf("BDAY") = "1985-04-12"
    Check "date", card.Text("BDAY"), "19850412"
    card.DateOf("BDAY") = "spring, maybe"
    Check "text", card.Component.First("BDAY").Parameter("VALUE") & card.DateOf("BDAY"), "textspring, maybe"
End Sub

Private Function Cards(ByVal text As String, problems As Collection) As Collection
    Dim bytes() As Byte
    bytes = Utf8Bytes(Replace(text, "/n", vbCrLf))
    Set Cards = ReadCards(bytes, UBound(bytes) + 1, problems)
End Function

Private Sub TestMalformed()
    Dim problems As Collection, all As Collection, one As Variant, entry As ContactEntry, card As ContactCard, bytes() As Byte, size As Long, kind As String, kind_ As Variant
    Set all = Cards("rubbish/nBEGIN:VCARD/nVERSION:3.0/nFN:A/nno colon here/nEND:VCARD/nBEGIN:VCARD/nVERSION:4.0/nFN:B", problems)
    Check "what can be read is read", all.Count, 2
    Check "and it is said", problems.Count > 0, True
    Check "line without colon", InStr(all(1).Format(), "no colon here") = 0 And InStr(problems(1) & problems(2) & problems(3), "left out: no colon here") > 0, True
    Set all = Cards("BEGIN:VCALENDAR/nVERSION:2.0/nEND:VCALENDAR", problems)
    Check "a calendar is no contact", all.Count & problems.Count, "01"
    ' None of these may stop the program.
    For Each one In Array("", "N", "N:", "N:;;;;;;;;;;;;", "FN:/nN:\", "PHOTO:data:", "PHOTO:data:image/png,x", "PHOTO;ENCODING=b:!!!", "PHOTO:data:;base64,", _
            "TEL;TYPE=:/nTEL;:1/nTEL;TYPE=""a:1", "ADR:;", "BDAY:/nBDAY:T/nREV:--", "GEO:geo:/nGEO:;", "KIND:/nMEMBER:", "UID:/nORG:;;;;", "item1.X-ABLabel:x/n.TEL:1", "EMAIL;PREF=1:")
        For Each kind_ In Array("2.1", "3.0", "4.0", "9")
            Set card = CardOf(one, kind_)
            Set entry = New ContactEntry
            entry.Describe card
            card.Photo bytes, size, kind
            ConvertCard card.Component, "3.0"
            ConvertCard card.Component, "4.0"
            card.Finish False
            Check "has a name: " & one, card.DisplayName <> "", True
        Next
    Next
End Sub

Private Function NewLibrary(ByVal name As String) As ContactLibrary
    Set NewLibrary = New ContactLibrary
    If Not NewLibrary.OpenHome(PathJoin(work, name)) Then Check "open " & name, NewLibrary.Problem, ""
End Function

Private Function Person(ByVal given As String, ByVal family As String, ByVal version As String) As ContactCard
    Set Person = New ContactCard
    Person.CreateNew version
    Person.NamePart(1) = given
    Person.NamePart(0) = family
    Person.DisplayName = Trim$(given & " " & family)
End Function

Private Function AddPhone(ByVal card As ContactCard, ByVal number As String) As ContactCard
    Dim field As New ContactField, all As Collection
    Set all = card.Fields("TEL")
    field.Text = number
    all.Add field
    card.SetFields "TEL", all
    Set AddPhone = card
End Function

Private Sub TestBook()
    Dim library As ContactLibrary, book As ContactBook, entry As ContactEntry, card As ContactCard, other As ContactLibrary
    Set library = NewLibrary("book")
    Set book = library.Books(1)
    Set entry = book.Save(AddPhone(Person("J" & ChrW$(246) & "rg", "M" & ChrW$(252) & "ller", "4.0"), "+49 (30) 123"), Nothing)
    book.Save Person("Ann", "Adams", "4.0"), Nothing
    Set other = New ContactLibrary
    Check "only one program at a time", other.OpenHome(PathJoin(work, "book")), False
    library.CloseHome
    Set library = NewLibrary("book")
    Set book = library.Books(1)
    Check "still there", book.Visible().Count, 2
    Check "search without marks", library.Find("muller jorg", Nothing).Count, 1
    Check "search by digits", library.Find("4930123", Nothing).Count, 1
    Check "search by nothing that is there", library.Find("muller adams", Nothing).Count, 0
    Check "order", library.Find("", Nothing)(1).Name, "Ann Adams"
    Set entry = library.Find("adams", Nothing)(1)
    book.Delete entry
    library.CloseHome
    Set library = NewLibrary("book")
    Check "deleted", library.Books(1).Visible().Count, 1
    Check "but kept aside", FolderNames(PathJoin(work, "book\books\" & library.Books(1).Id & "\removed")).Count, 1
    Set book = library.CreateBook("Second")
    Set entry = library.Find("", Nothing)(1)
    Check "moved", library.PutInto(entry, book, False).Name & library.Books(1).Visible().Count & book.Visible().Count, "J" & ChrW$(246) & "rg M" & ChrW$(252) & "ller01"
    library.CloseHome
End Sub

Private Sub TestJournal()
    Dim library As ContactLibrary, book As ContactBook, entry As ContactEntry, i As Long, folder As String, text As String, names As Collection
    Set library = NewLibrary("journal")
    Set book = library.Books(1)
    For i = 1 To 5
        Set entry = book.Save(Person("P" & i, "Tab" & vbTab & "\n" & i, "4.0"), Nothing)
    Next
    folder = PathJoin(work, "journal\books\" & book.Id)
    library.CloseHome
    ' A line cut off in the middle, a card without a line, a line without a card.
    ' (Each has its file in the Contacts folder, from which the last comes back.)
    text = ReadFileText(PathJoin(folder, "journal.txt"))
    WriteFileText PathJoin(folder, "journal.txt"), Left$(text, Len(text) - 20)
    WriteFileText PathJoin(folder, "cards\mine.vcf"), "BEGIN:VCARD" & vbCrLf & "VERSION:3.0" & vbCrLf & "FN:Put there" & vbCrLf & "N:;;;;" & vbCrLf & "UID:x" & vbCrLf & "END:VCARD" & vbCrLf
    Set names = FolderNames(PathJoin(folder, "cards"))
    For i = 1 To names.Count
        If names(i) <> "mine.vcf" And names(i) <> entry.Item.Id & ".vcf" Then RemoveFile PathJoin(folder, "cards\" & names(i)): Exit For
    Next
    Set library = NewLibrary("journal")
    Check "after a crash", library.Books(1).Visible().Count, 6
    Check "card without a line", library.Find("p5", Nothing).Count, 1
    Check "file put there", library.Find("put there", Nothing).Count, 1
    Set entry = library.Find("p5", Nothing)(1)
    For i = 1 To 230
        entry.Problem = "x"
        library.Books(1).Save library.Books(1).Card(entry), entry
    Next
    library.CloseHome
    Set library = NewLibrary("journal")
    Check "the journal stays small", UBound(Split(ReadFileText(PathJoin(folder, "journal.txt")), vbLf)), 6
    Check "and whole", library.Books(1).Visible().Count, 6
    library.CloseHome
End Sub

Private Sub TestImport()
    Dim library As ContactLibrary, problems As Collection, a As Long, b As Long, c As Long, path As String, text As String, all As Collection, entry As ContactEntry
    Set library = NewLibrary("import")
    path = PathJoin(work, "import\" & ChrW$(&H416) & ".vcf")
    text = "BEGIN:VCARD" & vbCrLf & "VERSION:3.0" & vbCrLf & "N:Doe;Jane;;;" & vbCrLf & "FN:Jane Doe" & vbCrLf & "X-UNKNOWN;P=""q:r"":v;w" & vbCrLf & _
        "UID:jane" & vbCrLf & "REV:2020-01-02T03:04:05Z" & vbCrLf & "END:VCARD" & vbCrLf & _
        "BEGIN:VCARD" & vbCrLf & "VERSION:4.0" & vbCrLf & "FN:No Uid" & vbCrLf & "iana-x.NEW-THING;A=b;C=d^ne:1" & vbCrLf & "END:VCARD" & vbCrLf
    WriteFileText path, text
    Check "import", library.ImportFile(path, library.Books(1), problems, a, b, c) & a & b & c & problems.Count, "True2000"
    Check "the same again", library.ImportFile(path, library.Books(1), problems, a, b, c) & a & b & c, "True002"
    Check "2.1 the same again", ImportTwice(library), "True001"
    WriteFileText path, Replace(text, "FN:Jane Doe", "FN:Jane D.")
    Check "one changed", library.ImportFile(path, library.Books(1), problems, a, b, c) & a & b & c, "True011"
    Check "export", library.ExportFile(path, library.Find("jane", Nothing), ""), True
    Check "export is what came in", ReadFileText(path), Replace(Left$(text, InStr(text, "END:VCARD") + 10), "FN:Jane Doe", "FN:Jane D.")
    library.ExportFile path, library.Find("no uid", Nothing), "3.0"
    Check "unknown properties in the other version", InStr(ReadFileText(path), "iana-x.NEW-THING;A=b;C=d^ne:1" & vbCrLf) > 0, True
    Check "no such file", library.ImportFile(path & "x", library.Books(1), problems, a, b, c), False
    library.CloseHome
End Sub

Private Function ImportTwice(ByVal library As ContactLibrary) As String
    Dim problems As Collection, a As Long, b As Long, c As Long, path As String
    path = PathJoin(work, "import\old.vcf")
    WriteFileText path, "BEGIN:VCARD" & vbCrLf & "VERSION:2.1" & vbCrLf & "N:Old;Otto" & vbCrLf & "TEL;WORK:1" & vbCrLf & "END:VCARD" & vbCrLf
    library.ImportFile path, library.Books(1), problems, a, b, c
    ImportTwice = library.ImportFile(path, library.Books(1), problems, a, b, c) & a & b & c
End Function

Private Sub TestFind()
    Dim library As ContactLibrary, i As Long, all As Collection, buffer As New WfcDavBuffer, path As String, bytes() As Byte
    Dim problems As Collection, a As Long, b As Long, c As Long, good As Boolean, started As Double
    Set library = NewLibrary("many")
    For i = 1 To 300
        buffer.Add "BEGIN:VCARD" & vbCrLf & "VERSION:4.0" & vbCrLf & "N:F" & Right$("000" & (i * 7919) Mod 1000, 3) & ";G" & i & vbCrLf & "FN:G" & i & vbCrLf & "UID:u" & i & vbCrLf & "END:VCARD" & vbCrLf
    Next
    path = PathJoin(work, "many\many.vcf")
    bytes = buffer.Bytes()
    WriteFileBytes path, bytes, buffer.Size
    started = Timer
    library.ImportFile path, library.Books(1), problems, a, b, c
    Print "300 contacts imported in " & Format$(Timer - started, "0.0") & " s"
    library.CloseHome
    started = Timer
    Set library = NewLibrary("many")
    Set all = library.Find("", Nothing)
    Print "opened and sorted in " & Format$(Timer - started, "0.0") & " s"
    good = all.Count = 300
    For i = 2 To all.Count
        If all(i - 1).SortKey > all(i).SortKey Then good = False
    Next
    Check "300 in order", good, True
    library.CloseHome
End Sub

' ----- With the server

Private Function SyncLibrary(ByVal name As String, ByVal mode As String) As ContactLibrary
    Dim account As ContactAccount
    Set SyncLibrary = NewLibrary(name & mode)
    Set account = SyncLibrary.AddAccount(server & mode & "/", "eva", "Gr" & ChrW$(252) & "n:7", "")
    If account Is Nothing Then Check "account " & name & mode, SyncLibrary.Problem & SyncLibrary.AskForHost, ""
End Function

Private Function Sync(ByVal library As ContactLibrary) As String
    Dim report As String
    If library.SyncAccount(library.Accounts(1), report) Then Sync = Replace(report, vbCrLf, "/") Else Sync = "FAILED " & library.Problem & library.AskForHost
End Function

Private Sub TestSync(ByVal mode As String)
    Dim one As ContactLibrary, two As ContactLibrary, book As ContactBook, other As ContactBook, entry As ContactEntry, card As ContactCard, before As Long
    Set one = SyncLibrary("one", mode)
    Set two = SyncLibrary("two", mode)
    Check "books found " & mode, one.Books.Count, 3
    Sync one
    Sync two
    Set book = one.Books(2)
    Set other = two.Books(2)
    before = other.Visible().Count
    Check "the same books", book.Name, other.Name
    Set entry = book.Save(AddPhone(Person("Nora", "Neu", book.NewestVersion), "555 1"), Nothing)
    Check "waiting", book.Waiting, 1
    one.CloseHome
    Set one = NewLibrary("one" & mode)
    Check "order of the books", one.Books(1).AccountId & "|" & one.Books(2).Name & "|" & one.Books(3).Name, "|My friends & co|My work & co"
    Set book = one.Books(2)
    Set entry = one.Find("nora", book)(1)
    Sync one
    Check "sent " & mode, book.Waiting & entry.Problem, "0"
    Sync two
    Check "arrived " & mode, two.Find("nora", other).Count & other.Visible().Count - before, "11"
    Check "the same text", other.CardText(two.Find("nora", other)(1)), book.CardText(entry)
    ' Changes on both sides that do not touch each other.
    Set card = book.Card(entry)
    card.Organization = "Acme"
    book.Save card, entry
    Set entry = two.Find("nora", other)(1)
    Set card = other.Card(entry)
    card.Text("NOTE") = "Likes tea"
    other.Save card, entry
    Sync one
    Sync two
    Sync one
    Set entry = one.Find("nora", book)(1)
    Set card = book.Card(entry)
    Check "both changes " & mode, card.Organization & card.Text("NOTE") & entry.HasConflict, "AcmeLikes teaFalse"
    ' After a start the program knows where it was.
    one.CloseHome
    Set one = NewLibrary("one" & mode)
    Check "nothing new " & mode, InStr(Sync(one), "new,") + InStr(Sync(one), "sent"), 0
    Set book = one.Books(2)
    If book.Name <> other.Name Then Set book = one.FindBook(other.Name)
    book.Delete one.Find("nora", book)(1)
    Sync one
    Sync two
    Check "deleted there " & mode, two.Find("nora", other).Count, 0
    one.CloseHome
    two.CloseHome
End Sub

Private Sub TestConflicts(ByVal mode As String)
    Dim one As ContactLibrary, two As ContactLibrary, a As ContactEntry, b As ContactEntry, choice As Variant, card As ContactCard, name As String, i As Long
    Set one = SyncLibrary("c", mode)
    Set two = SyncLibrary("d", mode)
    For Each choice In Array("mine", "theirs", "both")
        name = "K" & choice
        Set a = one.Books(2).Save(Person(name, "X", one.Books(2).NewestVersion), Nothing)
        Sync one
        Sync two
        Set b = two.Find(name, two.Books(2))(1)
        Set card = one.Books(2).Card(a)
        card.Text("NOTE") = "first"
        one.Books(2).Save card, a
        Set card = two.Books(2).Card(b)
        card.Text("NOTE") = "second"
        two.Books(2).Save card, b
        Sync one
        Sync two
        Check "conflict " & choice & mode, b.HasConflict & two.ConflictCount & two.Books(2).Card(b).Text("NOTE") & two.Books(2).ConflictCard(b).Text("NOTE"), "True1firstsecond"
        Check "resolved", two.Books(2).Resolve(b, choice) & two.ConflictCount, "True0"
        Sync two
        Sync one
        name = ""
        For i = 1 To one.Find("K" & choice, one.Books(2)).Count
            name = name & one.Books(2).Card(one.Find("K" & choice, one.Books(2))(i)).Text("NOTE") & " "
        Next
        If choice = "mine" Then Check "mine everywhere", name, "second "
        If choice = "theirs" Then Check "theirs everywhere", name, "first "
        If choice = "both" Then Check "both everywhere", Len(name) & (InStr(name, "first") > 0) & (InStr(name, "second") > 0), "13TrueTrue"
    Next
    one.CloseHome
    two.CloseHome
End Sub

' A server that says it takes only 3.0.
Private Sub TestOldVersion()
    Dim library As ContactLibrary, entry As ContactEntry, book As ContactBook, i As Long
    Set library = SyncLibrary("old", "old")
    For i = 2 To library.Books.Count
        If InStr(library.Books(i).Versions, "4.0") = 0 Then Set book = library.Books(i)
    Next
    If book Is Nothing Then Print "(no book that takes only 3.0)": library.CloseHome: Exit Sub
    Set entry = book.Save(Person("Vera", "Alt", "4.0"), Nothing)
    Sync library
    Check "sent as 3.0", book.Card(entry).Version & book.Waiting, "3.00"
    library.CloseHome
End Sub

Private Sub TestSecrets()
    Dim library As ContactLibrary, name As Variant, text As String
    Set library = NewLibrary("secret")
    Check "wrong password", library.AddAccount(server & "plain/", "eva", "no", "") Is Nothing, True
    Check "is told", library.BadSignIn & library.Accounts.Count & library.Books.Count, "True01"
    Check "no password", library.AddAccount(server & "plain/", "eva", "", "") Is Nothing, True
    library.CloseHome
    Set library = SyncLibrary("secret2", "plain")
    For Each name In FolderNames(PathJoin(work, "secret2plain\accounts"))
        text = text & ReadFileText(PathJoin(work, "secret2plain\accounts\" & name))
    Next
    Check "the password is in no file", InStr(text, "password=") > 0 And InStr(text, "n:7") = 0 And InStr(text, Base64Text(Utf8Bytes("Gr" & ChrW$(252) & "n:7"), 7)) = 0, True
    Check "account gone", library.RemoveAccount(library.Accounts(1)) & library.Accounts.Count & library.Books.Count, "True01"
    library.CloseHome
End Sub
