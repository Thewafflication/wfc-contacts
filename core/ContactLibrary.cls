VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ContactLibrary"
Option Explicit

' All address books and accounts of a user, and what goes across them.

Public Problem As String
Public AskForHost As String     ' after AddAccount: ask the user, then call it
                                ' again with this host in `hosts`
Public BadSignIn As Boolean
Public CountChanges As Long     ' what the last SyncAccount did, here and there
Public Lively As Boolean        ' the program has windows that must stay alive

Private home As String
Private cardsRoot As String         ' the folder with the folders of the books
Private allBooks As Collection
Private allAccounts As Collection
Private lockHandle As Long
Private settings As Collection      ' "name=value" by name
Private running As WfcDavSync
Private working As WfcDavClient     ' what Cancel stops
Private stopped As Boolean

Private Sub Class_Initialize()
    Set allBooks = New Collection
    Set allAccounts = New Collection
    Set settings = New Collection
End Sub

' The folder that is used when none is given.
Public Function DefaultHome() As String
    DefaultHome = Environ$("WFC_CONTACTS_HOME")
    If DefaultHome = "" Then DefaultHome = UsualHome()
End Function

Private Function UsualHome() As String
    UsualHome = PathJoin(Environ$("APPDATA"), "wfc-contacts")
End Function

' Where the files of the contacts are: the Contacts folder of Windows. With
' another home than the usual one all stays together in that one.
Private Function RootFor(ByVal path As String) As String
    RootFor = Environ$("WFC_CONTACTS_FOLDER")
    If RootFor <> "" Then Exit Function
    If LCase$(path) = LCase$(UsualHome()) Then RootFor = ContactsPlace() Else RootFor = PathJoin(path, "Contacts")
End Function

Public Function OpenHome(ByVal path As String) As Boolean
    Dim name As Variant, book As ContactBook, account As ContactAccount, again As Boolean
    home = path
    If Not MakeFolder(PathJoin(home, "books")) Or Not MakeFolder(PathJoin(home, "accounts")) Then
        Problem = "The folder " & home & " cannot be made."
        Exit Function
    End If
    lockHandle = LockFile(PathJoin(home, "lock"))
    If lockHandle = 0 Then
        Problem = "The address book is open in another program (" & home & ")."
        Exit Function
    End If
    LoadSettings
    cardsRoot = RootFor(home)
    For Each name In FolderNames(PathJoin(home, "accounts"))
        If Right$(name, 4) = ".txt" Then
            Set account = New ContactAccount
            account.Id = Left$(name, Len(name) - 4)
            If account.Load(PathJoin(home, "accounts\" & name)) Then allAccounts.Add account, account.Id
        End If
    Next
    For Each name In FolderNames(PathJoin(home, "books"))
        If Right$(name, 1) = "\" Then
            Set book = New ContactBook
            book.Id = Left$(name, Len(name) - 1)
            If book.Load(PathJoin(home, "books\" & book.Id), cardsRoot) Then PlaceBook book
        End If
    Next
    If allBooks.Count = 0 Then TakeUp
    If allBooks.Count = 0 Then If CreateBook("Contacts") Is Nothing Then Exit Function
    OpenHome = True
    ' (A program with windows shows them first.)
    If Lively Then Exit Function
    LookAtFiles
    For Each book In allBooks
        ' (Gone for a moment only, or deleted?)
        If book.Files.Waiting Then again = True
    Next
    If again Then
        WaitShortly 900
        LookAtFiles
    End If
End Function

' The folders of address books that this home does not know: after a new
' installation, or when only the Contacts folder came back from a backup.
Private Sub TakeUp()
    Dim name As Variant, id As String
    For Each name In FolderNames(cardsRoot)
        If Right$(name, 1) = "\" Then
            id = OwnerOf(PathJoin(cardsRoot, Left$(name, Len(name) - 1)))
            If Len(id) = 36 And Not id Like "*[!0-9a-f-]*" Then If BookOf(id) Is Nothing Then CreateBook Left$(name, Len(name) - 1), id
        End If
    Next
End Sub

Public Sub CloseHome()
    UnlockFile lockHandle
    lockHandle = 0
End Sub

Public Property Get Folder() As String
    Folder = home
End Property

' The Contacts folder, or what is used instead.
Public Property Get CardsFolder() As String
    CardsFolder = cardsRoot
End Property

' Takes over what was done to the files of all books. The result is how many
' contacts changed.
Public Function LookAtFiles() As Long
    Dim book As ContactBook
    StopFiles = False
    LivelyFiles = Lively
    For Each book In allBooks
        If StopFiles Then Exit For
        LookAtFiles = LookAtFiles + book.Files.Look()
    Next
End Function

' How many contacts of version 0.2 got their first files at this start.
Public Property Get CountMoved() As Long
    Dim book As ContactBook
    For Each book In allBooks
        If book.Files.Path <> "" Then CountMoved = CountMoved + book.Files.CountMoved
    Next
End Property

' The contact whose file this is, or Nothing.
Public Function EntryOfFile(ByVal path As String) As ContactEntry
    Dim book As ContactBook, at As Long
    at = InStrRev(path, "\")
    If at < 2 Then Exit Function
    For Each book In allBooks
        If LCase$(Left$(path, at - 1)) = LCase$(book.Files.Path) Then Set EntryOfFile = book.Files.EntryNamed(Mid$(path, at + 1))
    Next
End Function

' ----- Settings: a line name=value for each in settings.txt

Private Sub LoadSettings()
    Dim one As Variant
    On Error Resume Next
    For Each one In Split(Replace(ReadFileText(PathJoin(home, "settings.txt")), vbCr, ""), vbLf)
        If InStr(one, "=") > 1 Then settings.Add CStr(one), Left$(one, InStr(one, "=") - 1)
    Next
End Sub

' "" when it was never set.
Public Property Get Setting(ByVal name As String) As String
    Dim one As String
    On Error Resume Next
    one = settings(name)
    Setting = Mid$(one, Len(name) + 2)
End Property

Public Property Let Setting(ByVal name As String, ByVal value As String)
    Dim one As Variant, text As String
    On Error Resume Next
    settings.Remove name
    On Error GoTo 0
    settings.Add name & "=" & value, name
    For Each one In settings
        text = text & one & vbLf
    Next
    WriteFileText PathJoin(home, "settings.txt"), text
End Property

' ----- Books

Public Property Get Books() As Collection
    Set Books = allBooks
End Property

Public Function BookOf(ByVal id As String) As ContactBook
    On Error Resume Next
    Set BookOf = allBooks(id)
End Function

' A book by its name or the beginning of its Id.
Public Function FindBook(ByVal name As String) As ContactBook
    Dim book As ContactBook
    For Each book In allBooks
        If LCase$(book.Name) = LCase$(name) Or (Len(name) >= 4 And Left$(book.Id, Len(name)) = LCase$(name)) Then Set FindBook = book: Exit Function
    Next
End Function

' The books on this PC come first, then those of each account, by their names.
Private Sub PlaceBook(ByVal book As ContactBook)
    Dim i As Long
    For i = 1 To allBooks.Count
        If BookKey(allBooks(i)) > BookKey(book) Then allBooks.Add book, book.Id, i: Exit Sub
    Next
    allBooks.Add book, book.Id
End Sub

Private Function BookKey(ByVal book As ContactBook) As String
    BookKey = book.AccountId & " " & FoldText(book.Name) & " " & book.Id
End Function

Public Function CreateBook(ByVal name As String, Optional ByVal id As String) As ContactBook
    Dim book As New ContactBook
    book.Id = IIf(id = "", NewUuid(), id)
    book.Name = name
    If Not book.Create(PathJoin(home, "books\" & book.Id), cardsRoot) Then Problem = "The address book cannot be written to " & home & ".": Exit Function
    PlaceBook book
    Set CreateBook = book
End Function

' Takes a book out of the program. Its folder goes to `removed`, not away.
Public Function RemoveBook(ByVal book As ContactBook) As Boolean
    MakeFolder PathJoin(home, "removed")
    book.Files.Look
    book.Files.TakeAllAway
    If Not MoveFile(PathJoin(home, "books\" & book.Id), PathJoin(home, "removed\book-" & book.Id)) Then
        Problem = "The address book cannot be moved."
        Exit Function
    End If
    allBooks.Remove book.Id
    RemoveBook = True
End Function

' Moves or copies a contact into another book.
Public Function PutInto(ByVal entry As ContactEntry, ByVal target As ContactBook, ByVal keep As Boolean) As ContactEntry
    Dim card As ContactCard, source As ContactBook
    Set source = BookOf(entry.BookId)
    Set card = source.Card(entry)
    If card Is Nothing Or target.ReadOnly Or (source.ReadOnly And Not keep) Then Exit Function
    ConvertCard card.Component, target.NewestVersion
    If keep Or Not target.FindUid(card.Uid) Is Nothing Then card.Uid = NewUuid()
    Set PutInto = target.Save(card, Nothing)
    If Not keep And Not PutInto Is Nothing Then source.Delete entry
End Function

' ----- Import and export

' Reads a file of cards into a book. A card whose UID is there replaces that
' one if it says something else. The counts come back in the last arguments.
Public Function ImportFile(ByVal path As String, ByVal book As ContactBook, problems As Collection, _
        added As Long, changed As Long, same As Long) As Boolean
    Dim bytes() As Byte, size As Long, card As ContactCard, entry As ContactEntry, before As ContactCard
    added = 0: changed = 0: same = 0
    Set problems = New Collection
    If book.ReadOnly Then Problem = "The address book " & book.Name & " can only be read.": Exit Function
    If Not ReadFileBytes(path, bytes, size) Then Problem = "The file " & path & " cannot be read.": Exit Function
    For Each card In ReadCards(bytes, size, problems)
        If card.Version <> book.NewestVersion And InStr(book.Versions, " " & card.Version & " ") = 0 And book.AccountId <> "" Then _
            ConvertCard card.Component, book.NewestVersion
        Set entry = book.FindUid(card.Uid)
        If card.Uid = "" Then Set entry = book.Twin(card)
        If Not entry Is Nothing Then If entry.Item.Deleted Then Set entry = Nothing: card.Uid = NewUuid()
        If entry Is Nothing Then
            book.Save card, Nothing, True
            added = added + 1
        Else
            Set before = book.Card(entry)
            If Not before Is Nothing Then ConvertCard before.Component, card.Version
            If card.Uid = "" Then card.Uid = entry.Uid
            If Not before Is Nothing And card.Text("REV") = "" Then before.Component.RemoveAll "REV"
            If before Is Nothing Then
                book.Save card, entry, True
                changed = changed + 1
            ElseIf SameComponents(before.Component, card.Component) Then
                same = same + 1
            Else
                book.Save card, entry, True
                changed = changed + 1
            End If
        End If
    Next
    If book.TakeSaveFailure() Then Problem = "Not everything could be saved in " & home & ".": Exit Function
    ImportFile = True
End Function

' Writes contacts into one file. `version` is "3.0", "4.0" or "" for each as it is.
Public Function ExportFile(ByVal path As String, ByVal entries As Collection, ByVal version As String) As Boolean
    Dim entry As ContactEntry, out As New WfcDavBuffer, card As ContactCard, bytes() As Byte
    For Each entry In entries
        Set card = BookOf(entry.BookId).Card(entry)
        If card Is Nothing Then
            out.Add BookOf(entry.BookId).CardText(entry)
        Else
            If version <> "" Then ConvertCard card.Component, version
            card.Component.FormatInto out
        End If
    Next
    bytes = out.Bytes()
    ExportFile = WriteFileBytes(path, bytes, out.Size)
    If Not ExportFile Then Problem = "The file " & path & " cannot be written."
End Function

' The contacts of one book, or of all when it is Nothing, that have all words
' of a search, in the order of their names.
Public Function Find(ByVal query As String, ByVal book As ContactBook, Optional ByVal groupMembers As String) As Collection
    Dim one As ContactBook, entry As ContactEntry, found() As ContactEntry, n As Long, i As Long, all As New Collection
    ReDim found(0 To 255)
    query = FoldText(Trim$(query))
    For Each one In allBooks
        If book Is Nothing Or book Is one Then
            For Each entry In one.Visible()
                If groupMembers = "" Or InStr(groupMembers, " " & entry.Uid & " ") > 0 Then
                    If query = "" Or entry.Matches(query) Then
                        If n > UBound(found) Then ReDim Preserve found(0 To n * 2)
                        Set found(n) = entry
                        n = n + 1
                    End If
                End If
            Next
        End If
    Next
    SortEntries found, n
    For i = 0 To n - 1
        all.Add found(i)
    Next
    Set Find = all
End Function

' (Merge sort: equal names keep their order, and sorted parts cost little.)
Private Sub SortEntries(list() As ContactEntry, ByVal count As Long)
    Dim keys() As String, order() As Long, other() As Long, width As Long, left_ As Long, middle As Long, right_ As Long
    Dim a As Long, b As Long, k As Long, out() As ContactEntry, takeLeft As Boolean
    If count < 2 Then Exit Sub
    ReDim keys(0 To count - 1)
    ReDim order(0 To count - 1)
    ReDim other(0 To count - 1)
    ReDim out(0 To count - 1)
    For k = 0 To count - 1
        keys(k) = list(k).SortKey
        order(k) = k
    Next
    width = 1
    Do While width < count
        For left_ = 0 To count - 1 Step width * 2
            middle = left_ + width
            If middle > count Then middle = count
            right_ = left_ + width * 2
            If right_ > count Then right_ = count
            a = left_
            b = middle
            For k = left_ To right_ - 1
                takeLeft = a < middle
                If takeLeft And b < right_ Then takeLeft = StrComp(keys(order(a)), keys(order(b)), vbBinaryCompare) <= 0
                If takeLeft Then
                    other(k) = order(a)
                    a = a + 1
                Else
                    other(k) = order(b)
                    b = b + 1
                End If
            Next
        Next
        For k = 0 To count - 1
            order(k) = other(k)
        Next
        width = width * 2
    Loop
    For k = 0 To count - 1
        Set out(k) = list(order(k))
    Next
    For k = 0 To count - 1
        Set list(k) = out(k)
    Next
End Sub

' ----- Accounts

Public Property Get Accounts() As Collection
    Set Accounts = allAccounts
End Property

Public Function AccountOf(ByVal id As String) As ContactAccount
    On Error Resume Next
    Set AccountOf = allAccounts(id)
End Function

' Finds the server of an address, signs in, and adds its address books. The
' result is Nothing when that fails; see Problem, BadSignIn and AskForHost.
Public Function AddAccount(ByVal address As String, ByVal user As String, ByVal password As String, _
        ByVal hosts As String) As ContactAccount
    Dim account As New ContactAccount, client As WfcDavClient
    Problem = ""
    AskForHost = ""
    BadSignIn = False
    account.Id = NewUuid()
    account.Name = Trim$(address)
    account.UserName = Trim$(user)
    account.Hosts = hosts
    If password = "" Then Problem = "A password is needed.": Exit Function
    If Not account.SetPassword(password) Then Problem = "Windows cannot protect the password, so it was not saved.": Exit Function
    Set client = account.NewClient(Lively)
    Set working = client
    TellProgress "Looking for the server..."
    If Not client.Discover(address) Then TakeProblem client: Exit Function
    account.Start = client.StartAddress
    account.UserName = client.UserName
    account.Hosts = client.TrustedHosts
    If Not TakeBooks(account, client) Then Exit Function
    If Not account.Save(PathJoin(home, "accounts\" & account.Id & ".txt")) Then Problem = "The account cannot be saved in " & home & ".": Exit Function
    allAccounts.Add account, account.Id
    Set AddAccount = account
End Function

Private Sub TakeProblem(ByVal client As WfcDavClient)
    Problem = client.Problem
    AskForHost = client.AskForHost
    BadSignIn = client.BadSignIn
End Sub

Public Function SetAccountPassword(ByVal account As ContactAccount, ByVal password As String) As Boolean
    If Not account.SetPassword(password) Then Exit Function
    SetAccountPassword = account.Save(PathJoin(home, "accounts\" & account.Id & ".txt"))
End Function

' Takes an account and its books out of the program. The server keeps all.
Public Function RemoveAccount(ByVal account As ContactAccount) As Boolean
    Dim book As ContactBook, all As New Collection
    For Each book In allBooks
        If book.AccountId = account.Id Then all.Add book
    Next
    For Each book In all
        If Not RemoveBook(book) Then Exit Function
    Next
    If Not RemoveFile(PathJoin(home, "accounts\" & account.Id & ".txt")) Then Problem = "The account cannot be removed.": Exit Function
    allAccounts.Remove account.Id
    If allBooks.Count = 0 Then CreateBook "Contacts"
    RemoveAccount = True
End Function

' Adds the books of an account that are new on the server.
Private Function TakeBooks(ByVal account As ContactAccount, ByVal client As WfcDavClient) As Boolean
    Dim all As Collection, one As WfcDavCollection, book As ContactBook, known As ContactBook
    Set all = client.Collections()
    If all Is Nothing Then TakeProblem client: Exit Function
    If all.Count = 0 Then
        If client.Homes.Count > 0 Then If client.CreateCollection(client.Homes(1), "Contacts") <> "" Then Set all = client.Collections()
        If all Is Nothing Then TakeProblem client: Exit Function
        If all.Count = 0 Then Problem = "The account has no address book.": Exit Function
    End If
    For Each one In all
        Set known = Nothing
        For Each book In allBooks
            If book.AccountId = account.Id And book.Address = one.Address Then Set known = book
        Next
        If known Is Nothing Then
            Set known = CreateBook(one.DisplayName)
            If known Is Nothing Then Exit Function
            known.AccountId = account.Id
            known.Address = one.Address
        End If
        known.Name = one.DisplayName
        known.Versions = one.Versions
        known.ReadOnly = one.ReadOnly
        If Not known.SaveFacts() Then Problem = "The address book cannot be saved in " & home & ".": Exit Function
        known.Files.Follow
        If known.Files.Path = "" Then known.Files.Look
        allBooks.Remove known.Id
        PlaceBook known
    Next
    TakeBooks = True
End Function

' ----- Synchronization

Public Sub Cancel()
    stopped = True
    StopFiles = True
    If Not running Is Nothing Then running.Cancel
    If Not working Is Nothing Then working.Transport.Cancel
End Sub

' Synchronizes all books of an account. `report` tells what happened.
Public Function SyncAccount(ByVal account As ContactAccount, report As String) As Boolean
    Dim client As WfcDavClient, book As ContactBook, sync As WfcDavSync, mine As New Collection, good As Boolean
    Dim store As WfcDavStore
    Problem = ""
    AskForHost = ""
    BadSignIn = False
    stopped = False
    report = ""
    CountChanges = 0
    If Not account.HasPassword Then
        Problem = "The password of " & account.Name & " cannot be opened by this Windows user. Type it again."
        BadSignIn = True
        Exit Function
    End If
    LookAtFiles
    Set client = account.NewClient(Lively)
    Set working = client
    TellProgress account.Name & ": Signing in..."
    If Not client.Discover(account.Start) Then TakeProblem client: Exit Function
    If Not TakeBooks(account, client) Then Exit Function
    For Each book In allBooks
        If book.AccountId = account.Id Then mine.Add book
    Next
    good = True
    For Each book In mine
        If stopped Then Problem = "Cancelled.": good = False: Exit For
        Set sync = New WfcDavSync
        Set sync.Client = client
        sync.Address = book.Address
        sync.Version = IIf(book.NewestVersion = "4.0", "4.0", "")
        sync.ReadOnly = book.ReadOnly
        Set running = sync
        Set store = book
        If sync.Run(store) Then
            book.LastProblem = ""
            book.LastSync = UtcStamp()
        Else
            book.LastProblem = sync.Problem
            Problem = book.Name & ": " & sync.Problem
            BadSignIn = client.BadSignIn
            AskForHost = client.AskForHost
            good = False
        End If
        Set running = Nothing
        CountChanges = CountChanges + sync.CountAdded + sync.CountUpdated + sync.CountGone + sync.CountSent + sync.CountRemoved + sync.CountRefused
        If book.TakeSaveFailure() Then Problem = "Not everything could be saved in " & home & ".": good = False
        book.SaveFacts
        report = report & book.Name & ": " & Summary(sync) & vbCrLf
        If BadSignIn Or client.Status = 0 And Not good Then Exit For
    Next
    SyncAccount = good
End Function

Private Function Summary(ByVal sync As WfcDavSync) As String
    Dim out As String
    Count out, sync.CountAdded, "new"
    Count out, sync.CountUpdated, "changed"
    Count out, sync.CountGone, "deleted on the server"
    Count out, sync.CountSent, "sent"
    Count out, sync.CountRemoved, "deleted there"
    Count out, sync.CountRefused, "refused by the server"
    Summary = IIf(out = "", "nothing new", out)
End Function

Private Sub Count(out As String, ByVal number As Long, ByVal what As String)
    If number > 0 Then out = out & IIf(out = "", "", ", ") & number & " " & what
End Sub

' How many contacts have two versions that the user has to look at.
Public Property Get ConflictCount() As Long
    Dim book As ContactBook, entry As ContactEntry
    For Each book In allBooks
        For Each entry In book.Visible()
            If entry.HasConflict Then ConflictCount = ConflictCount + 1
        Next
    Next
End Property
