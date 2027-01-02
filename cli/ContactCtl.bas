Attribute VB_Name = "ContactCtl"
Option Explicit

' contactctl: the address book on the command line.

Private library As ContactLibrary
Private words As Collection         ' what is no option
Private bookName As String
Private version As String
Private user As String
Private trusted As String
Private home As String

Sub Main()
    Dim code As Long
    Set library = New ContactLibrary
    Set words = New Collection
    If Not ReadArguments() Then
        EndWithCode 2
    End If
    If words.Count = 0 Then Help: Exit Sub
    If words(1) = "help" Then Help: Exit Sub
    If Not library.OpenHome(IIf(home = "", library.DefaultHome(), home)) Then
        TellLine "contactctl: " & library.Problem
        EndWithCode 1
    End If
    If words(1) <> "files" Then TellTrouble
    code = Work()
    library.CloseHome
    If code <> 0 Then EndWithCode code
End Sub

Private Sub Help()
    TellLine "contactctl: contacts on the command line"
    TellLine ""
    TellLine "  contactctl list [words]                 contacts, all or those with the words"
    TellLine "  contactctl show <words>                 the card of each contact found"
    TellLine "  contactctl import <file.vcf>            vCard 2.1, 3.0 or 4.0"
    TellLine "  contactctl export <file.vcf> [words]"
    TellLine "  contactctl books"
    TellLine "  contactctl add-book <name>"
    TellLine "  contactctl accounts"
    TellLine "  contactctl add-account <address>        an e-mail address, a domain or https://..."
    TellLine "                                          asks for the password, or reads it from a pipe"
    TellLine "  contactctl remove-account <address>     the server keeps its contacts"
    TellLine "  contactctl sync"
    TellLine "  contactctl files                        the folder of each address book, and what is wrong"
    TellLine "  contactctl files restore                writes files and folders again that are gone"
    TellLine "  contactctl files delete                 deletes the contacts whose files are gone"
    TellLine "  contactctl conflicts                    contacts that were changed here and there"
    TellLine "  contactctl resolve <id> mine|theirs|both"
    TellLine ""
    TellLine "  --book <name>         only this address book"
    TellLine "  --version 3.0|4.0     of the exported cards (else each as it is)"
    TellLine "  --user <name>         when it is not the e-mail address"
    TellLine "  --trust <host>        lets the password go to this host too"
    TellLine "  --home <folder>       keeps all in this folder, the contacts too"
    TellLine ""
    TellLine "The exit code is 0 when all went well, 1 for a failure, 2 for a wrong call."
End Sub

Private Function ReadArguments() As Boolean
    Dim all As New Collection, text As String, i As Long, one As String, word As String, quoted As Boolean, begun As Boolean
    text = CommandText()
    For i = 1 To Len(text)
        one = Mid$(text, i, 1)
        If one = """" Then
            quoted = Not quoted
            begun = True
        ElseIf one = " " And Not quoted Then
            If begun Then all.Add word
            word = ""
            begun = False
        Else
            word = word & one
            begun = True
        End If
    Next
    If begun Then all.Add word
    i = 1
    Do While i <= all.Count
        If Left$(all(i), 2) = "--" Then
            If i = all.Count Then TellLine "contactctl: " & all(i) & " needs a value": Exit Function
            Select Case all(i)
                Case "--book": bookName = all(i + 1)
                Case "--version": version = all(i + 1)
                Case "--user": user = all(i + 1)
                Case "--trust": trusted = Trim$(trusted & " " & LCase$(all(i + 1)))
                Case "--home": home = all(i + 1)
                Case Else: TellLine "contactctl: unknown option " & all(i): Exit Function
            End Select
            i = i + 1
        Else
            words.Add all(i)
        End If
        i = i + 1
    Loop
    If version <> "" And version <> "3.0" And version <> "4.0" Then TellLine "contactctl: the version is 3.0 or 4.0": Exit Function
    ReadArguments = True
End Function

Private Function Rest_(ByVal first As Long) As String
    Dim i As Long
    For i = first To words.Count
        Rest_ = Trim$(Rest_ & " " & words(i))
    Next
End Function

Private Function Fail(ByVal text As String) As Long
    TellLine "contactctl: " & text
    Fail = 1
End Function

Private Function Needs(ByVal count As Long, ByVal what As String) As Boolean
    Needs = words.Count < count + 1
    If Needs Then TellLine "contactctl: " & words(1) & " needs " & what
End Function

Private Function Work() As Long
    Dim book As ContactBook, entry As ContactEntry, account As ContactAccount, found As Collection, one As Variant
    Dim problems As Collection, added As Long, changed As Long, same As Long, report As String, good As Boolean
    If bookName <> "" Then
        Set book = library.FindBook(bookName)
        If book Is Nothing Then Work = Fail("there is no address book " & bookName): Exit Function
    End If
    Select Case words(1)
        Case "list"
            For Each entry In library.Find(Rest_(2), book)
                TellLine Left$(entry.Item.Id, 8) & "  " & entry.Name & ListPart(entry.Organization, entry.Name) & ListPart(entry.Mail) & _
                    ListPart(entry.Phone) & IIf(entry.Kind = "group", "  (group)", "") & IIf(entry.HasConflict, "  (conflict)", "") & _
                    IIf(entry.Problem <> "", "  (not taken by the server: " & entry.Problem & ")", "")
            Next
        Case "show"
            If Needs(1, "words to search for") Then Work = 2: Exit Function
            For Each entry In library.Find(Rest_(2), book)
                TellLine Replace(library.BookOf(entry.BookId).CardText(entry), vbCrLf, vbLf)
            Next
        Case "import"
            If Needs(1, "a file") Then Work = 2: Exit Function
            If book Is Nothing Then Set book = library.Books(1)
            good = library.ImportFile(FullPath(words(2)), book, problems, added, changed, same)
            For Each one In problems
                TellLine "note: " & one
            Next
            If Not good Then Work = Fail(library.Problem): Exit Function
            TellLine added & " new, " & changed & " changed, " & same & " already there, in " & book.Name
        Case "export"
            If Needs(1, "a file") Then Work = 2: Exit Function
            Set found = library.Find(Rest_(3), book)
            If Not library.ExportFile(FullPath(words(2)), found, version) Then Work = Fail(library.Problem): Exit Function
            TellLine found.Count & " contacts written"
        Case "books"
            For Each book In library.Books
                Set account = library.AccountOf(book.AccountId)
                report = "on this PC"
                If Not account Is Nothing Then report = account.Name
                TellLine Left$(book.Id, 8) & "  " & book.Name & "  " & book.Visible().Count & " contacts  " & report & _
                    IIf(book.ReadOnly, "  (read only)", "") & IIf(book.Waiting > 0, "  (" & book.Waiting & " to send)", "") & _
                    IIf(book.LastProblem <> "", "  (" & book.LastProblem & ")", "")
            Next
        Case "add-book"
            If Needs(1, "a name") Then Work = 2: Exit Function
            If library.CreateBook(Rest_(2)) Is Nothing Then Work = Fail(library.Problem)
            library.LookAtFiles
        Case "accounts"
            For Each account In library.Accounts
                TellLine Left$(account.Id, 8) & "  " & account.Name & "  " & account.UserName & "  " & account.Start
            Next
        Case "add-account"
            If Needs(1, "an address") Then Work = 2: Exit Function
            Work = AddAccount(words(2))
        Case "remove-account"
            If Needs(1, "an address") Then Work = 2: Exit Function
            Set account = FindAccount(words(2))
            If account Is Nothing Then Work = Fail("there is no account " & words(2)): Exit Function
            If Not library.RemoveAccount(account) Then Work = Fail(library.Problem)
        Case "sync"
            If library.Accounts.Count = 0 Then TellLine "There is no account. See contactctl add-account."
            For Each account In library.Accounts
                good = library.SyncAccount(account, report)
                TellPart Replace(report, vbCrLf, vbLf)
                If Not good Then Work = Fail(account.Name & ": " & library.Problem)
            Next
            If library.ConflictCount > 0 Then TellLine library.ConflictCount & " conflicts: see contactctl conflicts"
        Case "files"
            If words.Count > 1 Then If words(2) <> "restore" And words(2) <> "delete" Then TellLine "contactctl: say restore or delete": Work = 2: Exit Function
            Work = FilesOfBooks(book)
        Case "conflicts"
            For Each entry In library.Find("", book)
                If entry.HasConflict Then
                    Set book = library.BookOf(entry.BookId)
                    TellLine Left$(entry.Item.Id, 8) & "  " & entry.Name & "  in " & book.Name
                    TellLine "--- the server's, in use now"
                    TellPart Replace(book.CardText(entry), vbCrLf, vbLf)
                    TellLine "--- mine"
                    TellLine Replace(book.ConflictCard(entry).Format(), vbCrLf, vbLf)
                    Set book = Nothing
                End If
            Next
        Case "resolve"
            If Needs(2, "the id of a contact, and mine, theirs or both") Then Work = 2: Exit Function
            If InStr(" mine theirs both ", " " & words(3) & " ") = 0 Then TellLine "contactctl: say mine, theirs or both": Work = 2: Exit Function
            For Each entry In library.Find("", book)
                If Len(words(2)) >= 4 And Left$(entry.Item.Id, Len(words(2))) = words(2) And entry.HasConflict Then
                    If Not library.BookOf(entry.BookId).Resolve(entry, words(3)) Then Work = Fail("that did not work")
                    Exit Function
                End If
            Next
            Work = Fail("there is no conflict " & words(2))
        Case Else
            TellLine "contactctl: unknown command " & words(1) & "; see contactctl help"
            Work = 2
    End Select
End Function

Private Function ListPart(ByVal text As String, Optional ByVal known As String) As String
    If text <> "" And text <> known Then ListPart = "  " & text
End Function

' What is wrong with the files. Nothing was deleted for it.
Private Sub TellTrouble()
    Dim book As ContactBook
    For Each book In library.Books
        If book.Files.TroubleText <> "" Then TellLine "note: " & book.Name & ": " & book.Files.TroubleText & IIf(book.Files.Trouble = "", "", "; see contactctl files")
    Next
End Sub

Private Function FilesOfBooks(ByVal only As ContactBook) As Long
    Dim book As ContactBook
    For Each book In library.Books
        If only Is Nothing Or only Is book Then
            If words.Count = 1 Then
                TellLine book.Name & "  " & book.Files.Place & ListPart(book.Files.TroubleText)
            ElseIf words(2) = "restore" Then
                If Not book.Files.Restore() Then FilesOfBooks = Fail(book.Name & ": " & book.Files.TroubleText)
            Else
                TellLine book.Name & ": " & book.Files.AcceptDeletion() & " deleted"
            End If
        End If
    Next
End Function

Private Function FullPath(ByVal path As String) As String
    FullPath = Replace(path, "/", "\")
    If Not FullPath Like "?:*" And Left$(FullPath, 2) <> "\\" Then FullPath = PathJoin(CurDir$, FullPath)
End Function

Private Function FindAccount(ByVal name As String) As ContactAccount
    Dim account As ContactAccount
    For Each account In library.Accounts
        If LCase$(account.Name) = LCase$(name) Or (Len(name) >= 4 And Left$(account.Id, Len(name)) = name) Then Set FindAccount = account: Exit Function
    Next
End Function

Private Function AddAccount(ByVal address As String) As Long
    Dim account As ContactAccount, password As String, book As ContactBook
    TellPart "Password: "
    password = ReadSecretLine()
    TellLine ""
    Set account = library.AddAccount(address, user, password, trusted)
    If account Is Nothing Then
        AddAccount = Fail(library.Problem)
        If library.AskForHost <> "" Then TellLine "If that is right, add: --trust " & library.AskForHost
        Exit Function
    End If
    For Each book In library.Books
        If book.AccountId = account.Id Then TellLine "Found " & book.Name
    Next
    TellLine "Now run: contactctl sync"
End Function
