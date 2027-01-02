VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmMain
   Caption         =   "Contacts"
   ClientHeight    =   7800
   ClientWidth     =   12600
   BeginProperty Font
      Name            =   "Segoe UI"
      Size            =   9
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmMain.frx":0000
   KeyPreview      =   -1  'True
   ScaleHeight     =   7800
   ScaleWidth      =   12600
   StartUpPosition =   2
   Begin VB.CommandButton cmdNew
      Caption         =   "&New contact"
      BeginProperty Font
         Name            =   "Segoe UI"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Left            =   120
      TabIndex        =   0
      Top             =   105
      Width           =   1500
   End
   Begin VB.CommandButton cmdEdit
      Caption         =   "&Edit"
      BeginProperty Font
         Name            =   "Segoe UI"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Left            =   1680
      TabIndex        =   1
      Top             =   105
      Width           =   1000
      Enabled         =   0   'False
   End
   Begin VB.CommandButton cmdDelete
      Caption         =   "&Delete"
      BeginProperty Font
         Name            =   "Segoe UI"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Left            =   2740
      TabIndex        =   2
      Top             =   105
      Width           =   1000
      Enabled         =   0   'False
   End
   Begin VB.CommandButton cmdSync
      Caption         =   "&Synchronize"
      BeginProperty Font
         Name            =   "Segoe UI"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Left            =   3900
      TabIndex        =   3
      Top             =   105
      Width           =   1500
   End
   Begin VB.CommandButton cmdStop
      Caption         =   "Stop"
      BeginProperty Font
         Name            =   "Segoe UI"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Left            =   5460
      TabIndex        =   4
      Top             =   105
      Width           =   1000
      Visible         =   0   'False
   End
   Begin VB.PictureBox picSide
      BeginProperty Font
         Name            =   "Segoe UI"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6800
      Left            =   0
      TabIndex        =   5
      Top             =   600
      Width           =   2700
      AutoRedraw      =   -1  'True
      BackColor       =   &H00F7F3F0&
      BorderStyle     =   0  'None
   End
   Begin VB.VScrollBar vsbSide
      Height          =   6800
      Left            =   2460
      TabIndex        =   6
      Top             =   600
      Width           =   240
   End
   Begin VB.Label lblSearch
      Caption         =   "Sear&ch:"
      BeginProperty Font
         Name            =   "Segoe UI"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   2820
      TabIndex        =   7
      Top             =   690
      UseMnemonic     =   -1  'True
      Width           =   750
   End
   Begin VB.TextBox txtSearch
      BeginProperty Font
         Name            =   "Segoe UI"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   3600
      TabIndex        =   8
      Top             =   645
      Width           =   3000
   End
   Begin VB.PictureBox picList
      BeginProperty Font
         Name            =   "Segoe UI"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6320
      Left            =   2700
      TabIndex        =   9
      Top             =   1080
      Width           =   3900
      AutoRedraw      =   -1  'True
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
   End
   Begin VB.VScrollBar vsbList
      Height          =   6320
      Left            =   6600
      TabIndex        =   10
      Top             =   1080
      Width           =   240
   End
   Begin VB.Image imgPhoto
      Height          =   1200
      Left            =   7100
      Top             =   750
      Width           =   1200
      Stretch         =   -1  'True
      Visible         =   0   'False
   End
   Begin VB.Label lblName
      Caption         =   ""
      BeginProperty Font
         Name            =   "Segoe UI"
         Size            =   16
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   450
      Left            =   7100
      TabIndex        =   11
      Top             =   720
      UseMnemonic     =   0   'False
      Width           =   5300
   End
   Begin VB.Label lblOrganization
      Caption         =   ""
      BeginProperty Font
         Name            =   "Segoe UI"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   270
      Left            =   7100
      TabIndex        =   12
      Top             =   1230
      UseMnemonic     =   0   'False
      Width           =   5300
   End
   Begin VB.Label lblConflict
      Caption         =   "Changed here and on the server."
      BeginProperty Font
         Name            =   "Segoe UI"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   270
      Left            =   7100
      TabIndex        =   13
      Top             =   2070
      UseMnemonic     =   0   'False
      Width           =   3500
      ForeColor       =   &H000000C0&
      Visible         =   0   'False
   End
   Begin VB.CommandButton cmdResolve
      Caption         =   "&Compare..."
      BeginProperty Font
         Name            =   "Segoe UI"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Left            =   10700
      TabIndex        =   14
      Top             =   2010
      Width           =   1700
      Visible         =   0   'False
   End
   Begin VB.TextBox txtDetails
      BeginProperty Font
         Name            =   "Segoe UI"
         Size            =   10
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5200
      Left            =   7100
      TabIndex        =   15
      Top             =   2100
      Width           =   5400
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
   End
   Begin VB.Label lblStatus
      Caption         =   ""
      BeginProperty Font
         Name            =   "Segoe UI"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   120
      TabIndex        =   16
      Top             =   7485
      UseMnemonic     =   0   'False
      Width           =   12300
   End
   Begin VB.Timer tmrWork
      Left            =   0
      Top             =   0
      Enabled         =   0   'False
      Interval        =   150
   End
   Begin VB.Timer tmrAuto
      Enabled         =   0   'False
      Interval        =   1000
      Left            =   0
      Top             =   0
   End
   Begin MSComDlg.CommonDialog dlgFile
      Left            =   0
      Top             =   0
   End
   Begin VB.Menu mnuFile
      Caption         =   "&File"
      Begin VB.Menu mnuNewBook
         Caption         =   "New address &book..."
      End
      Begin VB.Menu mnuRemoveBook
         Caption         =   "&Remove address book..."
      End
      Begin VB.Menu mnuLine1
         Caption         =   "-"
      End
      Begin VB.Menu mnuImport
         Caption         =   "&Import vCard file..."
         Shortcut        =   ^I
      End
      Begin VB.Menu mnuExport
         Caption         =   "&Export what the list shows..."
         Shortcut        =   ^E
      End
      Begin VB.Menu mnuOpenFolder
         Caption         =   "&Open the folder of the contacts"
      End
      Begin VB.Menu mnuLine2
         Caption         =   "-"
      End
      Begin VB.Menu mnuExit
         Caption         =   "E&xit"
      End
   End
   Begin VB.Menu mnuContact
      Caption         =   "&Contact"
      Begin VB.Menu mnuNew
         Caption         =   "&New contact..."
         Shortcut        =   ^N
      End
      Begin VB.Menu mnuEdit
         Caption         =   "&Edit..."
      End
      Begin VB.Menu mnuDelete
         Caption         =   "&Delete"
      End
      Begin VB.Menu mnuMove
         Caption         =   "&Move to address book..."
      End
      Begin VB.Menu mnuLine3
         Caption         =   "-"
      End
      Begin VB.Menu mnuAddToGroup
         Caption         =   "&Add to group..."
      End
      Begin VB.Menu mnuTakeFromGroup
         Caption         =   "&Take out of this group"
      End
   End
   Begin VB.Menu mnuGroup
      Caption         =   "&Group"
      Begin VB.Menu mnuNewGroup
         Caption         =   "&New group..."
      End
      Begin VB.Menu mnuRenameGroup
         Caption         =   "&Rename this group..."
      End
      Begin VB.Menu mnuDeleteGroup
         Caption         =   "&Delete this group"
      End
   End
   Begin VB.Menu mnuAccount
      Caption         =   "&Account"
      Begin VB.Menu mnuSync
         Caption         =   "&Synchronize"
         Shortcut        =   {F5}
      End
      Begin VB.Menu mnuAutomatic
         Caption         =   "Synchronize a&utomatically"
         Checked         =   -1  'True
      End
      Begin VB.Menu mnuLine4
         Caption         =   "-"
      End
      Begin VB.Menu mnuAddAccount
         Caption         =   "&Add account..."
      End
      Begin VB.Menu mnuPassword
         Caption         =   "Change &password..."
      End
      Begin VB.Menu mnuRemoveAccount
         Caption         =   "&Remove account..."
      End
   End
   Begin VB.Menu mnuHelp
      Caption         =   "&Help"
      Begin VB.Menu mnuAbout
         Caption         =   "&About..."
      End
   End
End
Attribute VB_Name = "frmMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' The main window: address books and groups on the left, the contacts found in
' the middle, and the one that is selected on the right.

Private library As ContactLibrary
Private side As DrawnList
Private list As DrawnList
Private sideKinds As Collection     ' "all", "conflicts", "book", "group" or "head"
Private sideBooks As Collection     ' ContactBook or Nothing
Private sideEntries As Collection   ' the ContactEntry of a group, or Nothing
Private shown As Collection         ' of ContactEntry
Private busy As Boolean
Private leaving As Boolean
Private nextSync As Date            ' when it synchronizes by itself
Private signInFailed As Boolean     ' not by itself until the user did something
Private failures As Long            ' one after the other
Private lastSync As Date
Private nextLook As Date            ' when it looks at the files
Private askedAbout As String        ' the trouble with the files that the user put off
Private quickTest As Long           ' seconds; the tests cannot wait for minutes

Public Sub Start(ByVal opened As ContactLibrary, ByVal fileName As String)
    Dim entry As ContactEntry
    Set library = opened
    Show
    UseProgramIcon hwnd
    ShowSide "all", ""
    ' (The first time after 0.2 that writes all files.)
    SetBusy True
    library.LookAtFiles
    SetBusy False
    If leaving Then Unload Me: Exit Sub
    ShowSide "all", ""
    If library.Books.Count = 1 And shown.Count = 0 And library.Accounts.Count = 0 Then _
        lblStatus.Caption = "Add an account or import a file to begin. All works without an account too."
    mnuAutomatic.Checked = library.Setting("automatic") <> "0"
    If library.CountMoved > 0 Then _
        MsgBox "Your " & library.CountMoved & " contacts are files in" & vbCrLf & library.CardsFolder & vbCrLf & "now, where you can change them too. Other programs can see them there.", vbInformation, "Contacts"
    quickTest = Val(Environ$("WFC_CONTACTS_TEST_SECONDS"))
    SyncIn 2
    tmrAuto.Enabled = True
    If fileName <> "" Then
        Set entry = library.EntryOfFile(fileName)
        If entry Is Nothing Then ImportInto fileName Else ShowList entry.Item.Id
    End If
End Sub

Private Sub Form_Load()
    Set side = New DrawnList
    side.Attach picSide, vsbSide, 360, False
    Set list = New DrawnList
    list.Attach picList, vsbList, 660, True
    Set shown = New Collection
    Set sideKinds = New Collection
End Sub

Private Sub Form_Resize()
    Dim height_ As Single
    If WindowState = vbMinimized Or side Is Nothing Then Exit Sub
    If ScaleWidth < 9000 Or ScaleHeight < 4500 Then Exit Sub
    height_ = ScaleHeight - 1000
    picSide.Height = height_
    vsbSide.Height = height_
    picList.Height = height_ - 480
    vsbList.Height = height_ - 480
    lblStatus.Top = ScaleHeight - 315
    lblStatus.Width = ScaleWidth - 240
    txtDetails.Width = ScaleWidth - txtDetails.Left - 100
    PlaceDetails
    side.Paint
    list.Paint
End Sub

Private Sub PlaceDetails()
    Dim left_ As Single, top_ As Single
    left_ = IIf(imgPhoto.Visible, 8480, 7100)
    lblName.Left = left_
    lblOrganization.Left = left_
    lblName.Width = ScaleWidth - left_ - 100
    lblOrganization.Width = lblName.Width
    top_ = IIf(imgPhoto.Visible, 2070, 1650)
    lblConflict.Top = top_ + 60
    cmdResolve.Top = top_
    If lblConflict.Visible Then top_ = top_ + 480
    txtDetails.Top = top_
    txtDetails.Height = ScaleHeight - 450 - top_
End Sub

' ----- The left side

' Fills the left side and selects what it says, or "all" when that is gone.
Private Sub ShowSide(ByVal kind As String, ByVal id As String)
    Dim book As ContactBook, entry As ContactEntry, groups As Collection, selected As Long, account As ContactAccount, count As Long
    Dim total As Long, all As Collection
    side.Clear
    Set sideKinds = New Collection
    Set sideBooks = New Collection
    Set sideEntries = New Collection
    AddSide "all", "All contacts", Nothing, Nothing, 0
    count = library.ConflictCount
    If count > 0 Then
        AddSide "conflicts", "To compare (" & count & ")", Nothing, Nothing, 0
        If kind = "conflicts" Then selected = side.Count - 1
    End If
    For Each book In library.Books
        Set account = library.AccountOf(book.AccountId)
        If account Is Nothing Then AddSide "head", "On this PC", Nothing, Nothing, 0 Else AddSide "head", account.Name, Nothing, Nothing, 0
        AddSide "book", book.Name & IIf(book.ReadOnly, " (read only)", ""), book, Nothing, 1
        If kind = "book" And book.Id = id Then selected = side.Count - 1
        Set all = library.Find("", book)
        For Each entry In all
            If entry.Kind = "group" Then
                AddSide "group", entry.Name, book, entry, 2
                If kind = "group" And entry.Item.Id = id Then selected = side.Count - 1
            End If
        Next
    Next
    side.Selected = selected
    side.Paint
    ShowList ""
End Sub

Private Sub AddSide(ByVal kind As String, ByVal text As String, ByVal book As ContactBook, ByVal entry As ContactEntry, ByVal level As Long)
    ' (One heading for the books of one account.)
    If kind = "head" Then
        If side.LastHead = text Then Exit Sub
        side.AddHead text
    Else
        side.Add text, "", level
    End If
    sideKinds.Add kind
    sideBooks.Add book
    sideEntries.Add entry
End Sub

Private Property Get SideKind() As String
    If side.Selected >= 0 And side.Selected < sideKinds.Count Then SideKind = sideKinds(side.Selected + 1)
End Property

Private Property Get CurrentBook() As ContactBook
    If SideKind <> "" Then Set CurrentBook = sideBooks(side.Selected + 1)
End Property

Private Property Get CurrentGroup() As ContactEntry
    If SideKind <> "" Then Set CurrentGroup = sideEntries(side.Selected + 1)
End Property

' The book that a new contact goes to.
Private Function TargetBook() As ContactBook
    Dim book As ContactBook
    Set TargetBook = CurrentBook
    If Not TargetBook Is Nothing Then If Not TargetBook.ReadOnly Then Exit Function
    Set TargetBook = Nothing
    ' (That of an account before the one on this PC.)
    For Each book In library.Books
        If Not book.ReadOnly Then If TargetBook Is Nothing Or book.AccountId <> "" Then Set TargetBook = book: If book.AccountId <> "" Then Exit Function
    Next
    If TargetBook Is Nothing Then MsgBox "All address books can only be read.", vbExclamation
End Function

Private Sub ShowSideAgain(ByVal entryId As String)
    Dim kind As String, id As String
    kind = SideKind
    If kind = "book" Then id = CurrentBook.Id
    If kind = "group" Then id = CurrentGroup.Item.Id
    ShowSide kind, id
    ShowList entryId
End Sub

' ----- The list

' Shows what is found, with one contact selected.
Private Sub ShowList(ByVal entryId As String)
    Dim found As Collection, entry As ContactEntry, selected As Long, members As String, below As String
    If library Is Nothing Then Exit Sub
    If SideKind = "group" Then members = CurrentGroup.Members: If Trim$(members) = "" Then members = " - "
    Set found = library.Find(txtSearch.Text, CurrentBook, members)
    Set shown = New Collection
    list.Clear
    selected = -1
    For Each entry In found
        If entry.Kind <> "group" Or entry.HasConflict Then
            If SideKind <> "conflicts" Or entry.HasConflict Then
                shown.Add entry
                below = entry.Mail
                If below = "" Then below = entry.Phone
                If below = "" And entry.Organization <> entry.Name Then below = entry.Organization
                If entry.HasConflict Then below = "Changed here and on the server"
                If entry.Problem <> "" Then below = "Not taken by the server"
                list.Add entry.Name, below, 0
                If entry.Item.Id = entryId Then selected = shown.Count - 1
            End If
        End If
    Next
    If selected = -1 And shown.Count > 0 Then selected = 0
    list.Selected = selected
    list.Paint
    If Not busy Then lblStatus.Caption = shown.Count & IIf(shown.Count = 1, " contact", " contacts") & LastTime() & Unsent()
    ShowContact
End Sub

Private Function LastTime() As String
    If lastSync > 0 Then LastTime = "  -  synchronized at " & Format$(lastSync, "hh:nn")
End Function

' False when the synchronization has deleted a contact while a window was open.
Private Function StillThere(ByVal book As ContactBook, ByVal entry As ContactEntry) As Boolean
    StillThere = Not book.EntryOf(entry.Item.Id) Is Nothing
    If StillThere Then StillThere = Not entry.Item.Deleted
    If StillThere Then Exit Function
    MsgBox entry.Name & " was deleted on the server meanwhile.", vbInformation
    ShowSideAgain ""
End Function

Private Function Unsent() As String
    Dim book As ContactBook, count As Long
    For Each book In library.Books
        count = count + book.Waiting
        If book.LastProblem <> "" Then Unsent = Unsent & "  -  " & book.Name & ": " & book.LastProblem
        If book.Files.TroubleText <> "" Then Unsent = Unsent & "  -  " & book.Name & ": " & book.Files.TroubleText
    Next
    If count > 0 Then Unsent = "  -  " & count & IIf(count = 1, " change", " changes") & " to synchronize" & Unsent
End Function

Private Property Get Current() As ContactEntry
    If list.Selected >= 0 And list.Selected < shown.Count Then Set Current = shown(list.Selected + 1)
End Property

Private Sub ShowContact()
    Dim entry As ContactEntry, card As ContactCard, writable As Boolean
    Set entry = Current
    If Not entry Is Nothing Then
        Set card = library.BookOf(entry.BookId).Card(entry)
        writable = Not library.BookOf(entry.BookId).ReadOnly
    End If
    cmdEdit.Enabled = writable And Not card Is Nothing
    cmdDelete.Enabled = writable
    mnuEdit.Enabled = cmdEdit.Enabled
    mnuDelete.Enabled = writable
    mnuMove.Enabled = writable And library.Books.Count > 1
    mnuAddToGroup.Enabled = writable
    mnuTakeFromGroup.Enabled = writable And SideKind = "group"
    mnuRenameGroup.Enabled = SideKind = "group"
    mnuDeleteGroup.Enabled = SideKind = "group"
    If card Is Nothing Then
        lblName.Caption = ""
        lblOrganization.Caption = ""
        txtDetails.Text = ""
        imgPhoto.Visible = False
        lblConflict.Visible = False
        If Not entry Is Nothing Then lblName.Caption = entry.Name: txtDetails.Text = library.BookOf(entry.BookId).CardText(entry)
    Else
        lblName.Caption = card.DisplayName
        lblOrganization.Caption = PlaceOfWork(card)
        txtDetails.Text = DetailsOf(card) & IIf(entry.Problem = "", "", vbCrLf & "The server did not take this contact: " & entry.Problem)
        imgPhoto.Visible = ShowPhoto(card, imgPhoto)
        lblConflict.Visible = entry.HasConflict
    End If
    cmdResolve.Visible = lblConflict.Visible
    PlaceDetails
End Sub

' ----- Mouse and keys

Private Sub picSide_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If side.Click(Y) Then ShowList ""
End Sub

Private Sub picSide_KeyDown(KeyCode As Integer, Shift As Integer)
    If side.Key(KeyCode) Then ShowList ""
End Sub

Private Sub vsbSide_Change()
    side.Scroll
End Sub

Private Sub vsbSide_Scroll()
    side.Scroll
End Sub

Private Sub picList_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If list.Click(Y) Then ShowContact
    If Button = vbRightButton And Not Current Is Nothing Then PopupMenu mnuContact
End Sub

Private Sub picList_DblClick()
    If cmdEdit.Enabled Then cmdEdit_Click
End Sub

Private Sub picList_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then
        If cmdEdit.Enabled Then cmdEdit_Click
    ElseIf KeyCode = vbKeyDelete Then
        If cmdDelete.Enabled Then cmdDelete_Click
    ElseIf list.Key(KeyCode) Then
        ShowContact
    End If
End Sub

Private Sub vsbList_Change()
    list.Scroll
End Sub

Private Sub vsbList_Scroll()
    list.Scroll
End Sub

Private Sub txtSearch_Change()
    ShowList ""
End Sub

Private Sub txtSearch_KeyDown(KeyCode As Integer, Shift As Integer)
    ' Up and down move in the list while one types.
    If KeyCode = vbKeyUp Or KeyCode = vbKeyDown Or KeyCode = vbKeyPageUp Or KeyCode = vbKeyPageDown Then
        If list.Key(KeyCode) Then ShowContact
        KeyCode = 0
    ElseIf KeyCode = vbKeyEscape Then
        txtSearch.Text = ""
    End If
End Sub

' ----- Contacts

Private Sub cmdNew_Click()
    Dim book As ContactBook, card As ContactCard, entry As ContactEntry, group As ContactEntry, groupCard As ContactCard
    Set book = TargetBook()
    If book Is Nothing Then Exit Sub
    Set group = CurrentGroup
    Set card = New ContactCard
    card.CreateNew book.NewestVersion
    If Not frmContact.Edit(card, "New contact in " & book.Name) Then Exit Sub
    Set entry = book.Save(card, Nothing)
    If Not group Is Nothing Then If Not StillThere(book, group) Then Set group = Nothing
    If Not group Is Nothing Then
        Set groupCard = book.Card(group)
        groupCard.AddMember entry.Uid
        book.Save groupCard, group
    End If
    AfterSave book
    txtSearch.Text = ""
    ShowSideAgain entry.Item.Id
End Sub

Private Sub cmdEdit_Click()
    Dim book As ContactBook, card As ContactCard, entry As ContactEntry, before As String, revision As Long
    Set entry = Current
    If entry Is Nothing Then Exit Sub
    Set book = library.BookOf(entry.BookId)
    Set card = book.Card(entry)
    If card Is Nothing Then Exit Sub
    before = book.CardText(entry)
    If Not frmContact.Edit(card, card.DisplayName) Then Exit Sub
    If card.Format() = before Then Exit Sub
    ' (The synchronization may have brought another version meanwhile, or
    ' somebody changed the file.)
    book.Files.LookAt entry
    If book.CardText(entry) <> before Then
        If book.EntryOf(entry.Item.Id) Is Nothing Then
            Set entry = Nothing
        ElseIf MsgBox("This contact was changed by the synchronization or in its file while you edited it. Save yours over it?", vbYesNo + vbQuestion) = vbNo Then
            ShowSideAgain entry.Item.Id
            Exit Sub
        End If
    End If
    Set entry = book.Save(card, entry)
    AfterSave book
    ShowSideAgain entry.Item.Id
End Sub

Private Sub AfterSave(ByVal book As ContactBook)
    ' (Not at once: one change is often followed by another.)
    If book.AccountId <> "" Then SyncIn 20
    If book.TakeSaveFailure() Then MsgBox "The contact could not be written to the disk. Look whether there is room in" & vbCrLf & library.Folder, vbCritical
End Sub

Private Sub cmdDelete_Click()
    Dim entry As ContactEntry, book As ContactBook, at As Long
    Set entry = Current
    If entry Is Nothing Then Exit Sub
    Set book = library.BookOf(entry.BookId)
    If MsgBox("Delete " & entry.Name & "?" & IIf(book.AccountId = "", "", vbCrLf & "The next synchronization deletes it on the server too."), vbYesNo + vbQuestion) <> vbYes Then Exit Sub
    If Not StillThere(book, entry) Then Exit Sub
    at = list.Selected
    book.Delete entry
    AfterSave book
    ShowSideAgain ""
    If at >= shown.Count Then at = shown.Count - 1
    list.Selected = at
    list.Paint
    ShowContact
End Sub

Private Sub cmdResolve_Click()
    Dim entry As ContactEntry, book As ContactBook, choice As String
    Set entry = Current
    If entry Is Nothing Then Exit Sub
    Set book = library.BookOf(entry.BookId)
    choice = frmConflict.Ask(book.Card(entry), book.ConflictCard(entry))
    If choice = "" Then Exit Sub
    If Not StillThere(book, entry) Then Exit Sub
    If Not book.Resolve(entry, choice) Then MsgBox "That did not work. Both versions are still there.", vbExclamation
    AfterSave book
    ShowSideAgain entry.Item.Id
End Sub

Private Sub mnuMove_Click()
    Dim entry As ContactEntry, book As ContactBook, names As New Collection, books As New Collection, n As Long, source As ContactBook
    Set entry = Current
    If entry Is Nothing Then Exit Sub
    Set source = library.BookOf(entry.BookId)
    For Each book In library.Books
        If Not book.ReadOnly And Not book Is source Then names.Add BookTitle(book): books.Add book
    Next
    If names.Count = 0 Then MsgBox "There is no other address book that can be written.", vbInformation: Exit Sub
    n = frmChoose.Ask("Move " & entry.Name & " to:", names)
    If n = 0 Then Exit Sub
    If Not StillThere(source, entry) Then Exit Sub
    Set entry = library.PutInto(entry, books(n), False)
    AfterSave books(n)
    AfterSave source
    If entry Is Nothing Then ShowSideAgain "" Else ShowSideAgain entry.Item.Id
End Sub

Private Function BookTitle(ByVal book As ContactBook) As String
    Dim account As ContactAccount
    Set account = library.AccountOf(book.AccountId)
    If account Is Nothing Then BookTitle = book.Name & " (on this PC)" Else BookTitle = book.Name & " (" & account.Name & ")"
End Function

' ----- Groups

Private Sub mnuAddToGroup_Click()
    Dim entry As ContactEntry, book As ContactBook, one As ContactEntry, names As New Collection, groups As New Collection, n As Long, card As ContactCard
    Set entry = Current
    If entry Is Nothing Then Exit Sub
    Set book = library.BookOf(entry.BookId)
    For Each one In library.Find("", book)
        If one.Kind = "group" Then names.Add one.Name: groups.Add one
    Next
    If names.Count = 0 Then MsgBox "The address book " & book.Name & " has no group yet. Make one with Group, New group.", vbInformation: Exit Sub
    n = frmChoose.Ask("Add " & entry.Name & " to:", names)
    If n = 0 Then Exit Sub
    If Not StillThere(book, groups(n)) Then Exit Sub
    Set card = book.Card(groups(n))
    card.AddMember entry.Uid
    book.Save card, groups(n)
    AfterSave book
    ShowSideAgain entry.Item.Id
End Sub

Private Sub mnuTakeFromGroup_Click()
    Dim card As ContactCard, book As ContactBook, group As ContactEntry
    Set group = CurrentGroup
    If group Is Nothing Or Current Is Nothing Then Exit Sub
    Set book = CurrentBook
    Set card = book.Card(group)
    card.RemoveMember Current.Uid
    book.Save card, group
    AfterSave book
    ShowSideAgain ""
End Sub

Private Sub mnuNewGroup_Click()
    Dim name As String, book As ContactBook, card As ContactCard, entry As ContactEntry
    Set book = TargetBook()
    If book Is Nothing Then Exit Sub
    name = Trim$(InputBox("Name of the new group in " & book.Name & ":", "New group"))
    If name = "" Then Exit Sub
    Set card = New ContactCard
    card.CreateNew book.NewestVersion
    card.Kind = "group"
    card.DisplayName = name
    Set entry = book.Save(card, Nothing)
    AfterSave book
    ShowSide "group", entry.Item.Id
End Sub

Private Sub mnuRenameGroup_Click()
    Dim name As String, card As ContactCard, group As ContactEntry, book As ContactBook
    Set group = CurrentGroup
    If group Is Nothing Then Exit Sub
    Set book = CurrentBook
    If book.ReadOnly Then MsgBox "This address book can only be read.", vbExclamation: Exit Sub
    name = Trim$(InputBox("New name of the group:", "Rename", group.Name))
    If name = "" Then Exit Sub
    If Not StillThere(book, group) Then Exit Sub
    Set card = book.Card(group)
    If name = card.DisplayName Then Exit Sub
    card.DisplayName = name
    If card.Version = "3.0" Then card.NamePart(0) = name
    book.Save card, group
    AfterSave book
    ShowSideAgain ""
End Sub

Private Sub mnuDeleteGroup_Click()
    Dim book As ContactBook, group As ContactEntry
    Set group = CurrentGroup
    If group Is Nothing Then Exit Sub
    Set book = CurrentBook
    If book.ReadOnly Then MsgBox "This address book can only be read.", vbExclamation: Exit Sub
    If MsgBox("Delete the group " & group.Name & "? Its contacts stay.", vbYesNo + vbQuestion) <> vbYes Then Exit Sub
    If Not StillThere(book, group) Then Exit Sub
    book.Delete group
    AfterSave book
    ShowSide "book", book.Id
End Sub

' ----- Files and books

Private Sub mnuImport_Click()
    Dim name As String
    name = PickFile(dlgFile, False, "Import contacts", "vCard files (*.vcf;*.vcard)|*.vcf;*.vcard|All files|*.*")
    If name <> "" Then ImportInto name
End Sub

Private Sub ImportInto(ByVal name As String)
    Dim book As ContactBook, problems As Collection, a As Long, b As Long, c As Long, good As Boolean, text As String, i As Long
    Set book = TargetBook()
    If book Is Nothing Then Exit Sub
    Screen.MousePointer = vbHourglass
    lblStatus.Caption = "Importing..."
    lblStatus.Refresh
    good = library.ImportFile(name, book, problems, a, b, c)
    Screen.MousePointer = vbDefault
    AfterSave book
    ShowSide "book", book.Id
    text = a & " new, " & b & " changed, " & c & " already there, in " & book.Name & "."
    If Not good Then text = library.Problem & vbCrLf & text
    For i = 1 To problems.Count
        If i > 10 Then text = text & vbCrLf & "and " & (problems.Count - 10) & " more notes": Exit For
        text = text & vbCrLf & problems(i)
    Next
    MsgBox text, IIf(good, vbInformation, vbExclamation), "Import"
End Sub

Private Sub mnuExport_Click()
    Dim name As String, names As New Collection, n As Long
    If shown.Count = 0 Then MsgBox "The list is empty.", vbInformation: Exit Sub
    names.Add "Each card as it is"
    names.Add "vCard 4.0 (the newest)"
    names.Add "vCard 3.0 (most programs read it)"
    n = frmChoose.Ask("Write " & shown.Count & IIf(shown.Count = 1, " contact as:", " contacts as:"), names)
    If n = 0 Then Exit Sub
    name = PickFile(dlgFile, True, "Export contacts", "vCard files (*.vcf)|*.vcf")
    If name = "" Then Exit Sub
    If library.ExportFile(name, shown, Choose(n, "", "4.0", "3.0")) Then
        lblStatus.Caption = shown.Count & " written to " & name
    Else
        MsgBox library.Problem, vbExclamation
    End If
End Sub

Private Sub mnuNewBook_Click()
    Dim name As String, book As ContactBook
    name = Trim$(InputBox("Name of the new address book on this PC:", "New address book"))
    If name = "" Then Exit Sub
    Set book = library.CreateBook(name)
    If book Is Nothing Then MsgBox library.Problem, vbExclamation: Exit Sub
    ShowSide "book", book.Id
End Sub

Private Sub mnuRemoveBook_Click()
    Dim book As ContactBook
    If busy Then Exit Sub
    Set book = CurrentBook
    If book Is Nothing Then MsgBox "Select an address book on the left first.", vbInformation: Exit Sub
    If book.AccountId <> "" Then MsgBox "This address book belongs to an account. Account, Remove account takes it away.", vbInformation: Exit Sub
    If library.Books.Count = 1 Then MsgBox "The last address book stays.", vbInformation: Exit Sub
    If MsgBox("Remove the address book " & book.Name & " with " & book.Visible().Count & " contacts?" & vbCrLf & _
        "Its files leave " & library.CardsFolder & " and go to the folder ""removed"" in " & library.Folder, vbYesNo + vbQuestion) <> vbYes Then Exit Sub
    If Not library.RemoveBook(book) Then MsgBox library.Problem, vbExclamation
    ShowSide "all", ""
End Sub

' ----- Accounts

Private Sub mnuAddAccount_Click()
    If busy Then Exit Sub
    If Not frmAccount.AddTo(library) Then ShowSideAgain "": Exit Sub
    ShowSide "all", ""
    Synchronize False
End Sub

Private Function ChooseAccount(ByVal question As String) As ContactAccount
    Dim names As New Collection, one As ContactAccount, n As Long
    If library.Accounts.Count = 0 Then MsgBox "There is no account.", vbInformation: Exit Function
    For Each one In library.Accounts
        names.Add one.Name & " (" & one.UserName & ")"
    Next
    n = frmChoose.Ask(question, names)
    If n > 0 Then Set ChooseAccount = library.Accounts(n)
End Function

Private Sub mnuPassword_Click()
    Dim account As ContactAccount
    If busy Then Exit Sub
    Set account = ChooseAccount("New password for:")
    If account Is Nothing Then Exit Sub
    If frmAccount.ChangePassword(library, account) Then Synchronize False
End Sub

Private Sub mnuRemoveAccount_Click()
    Dim account As ContactAccount, book As ContactBook, count As Long
    If busy Then Exit Sub
    Set account = ChooseAccount("Remove which account?")
    If account Is Nothing Then Exit Sub
    For Each book In library.Books
        If book.AccountId = account.Id Then count = count + book.Waiting
    Next
    If MsgBox("Remove " & account.Name & " from this PC? The server keeps its contacts." & _
        IIf(count = 0, "", vbCrLf & count & " changes were not sent yet and will not be."), vbYesNo + vbQuestion) <> vbYes Then Exit Sub
    If Not library.RemoveAccount(account) Then MsgBox library.Problem, vbExclamation
    ShowSide "all", ""
End Sub

Private Sub cmdSync_Click()
    If library.Accounts.Count = 0 Then mnuAddAccount_Click Else Synchronize False
End Sub

' ----- By itself: after the start, every 15 minutes, and after a change

Private Sub mnuAutomatic_Click()
    mnuAutomatic.Checked = Not mnuAutomatic.Checked
    library.Setting("automatic") = IIf(mnuAutomatic.Checked, "1", "0")
    If mnuAutomatic.Checked Then SyncIn 2
End Sub

Private Sub SyncIn(ByVal seconds As Long)
    If quickTest > 0 And seconds > quickTest Then seconds = quickTest
    nextSync = DateAdd("s", seconds, Now)
End Sub

Private Sub tmrAuto_Timer()
    If busy Or leaving Then Exit Sub
    If Now >= nextLook And Forms.Count = 1 Then LookAtFiles
    If signInFailed Or Not mnuAutomatic.Checked Then Exit Sub
    If library.Accounts.Count = 0 Or Now < nextSync Then Exit Sub
    ' (Somebody edits a contact: later.)
    If Forms.Count > 1 Then Exit Sub
    Synchronize True
End Sub

' Takes over what was done to the files in Explorer, and asks about what may be
' an accident.
Private Sub LookAtFiles()
    Dim book As ContactBook, before As String, after As String, selected As String
    nextLook = DateAdd("s", 3, Now)
    before = Unsent()
    If library.LookAtFiles() > 0 Then
        If Not Current Is Nothing Then selected = Current.Item.Id
        If library.Accounts.Count > 0 Then SyncIn 20
        ShowSideAgain selected
    Else
        after = Unsent()
        If after <> before Then lblStatus.Caption = shown.Count & IIf(shown.Count = 1, " contact", " contacts") & LastTime() & after
    End If
    For Each book In library.Books
        If book.Files.Trouble <> "" Then If InStr(askedAbout, "|" & book.Id & book.Files.TroubleText & "|") = 0 Then AskAboutFiles book: Exit For
    Next
End Sub

Private Sub AskAboutFiles(ByVal book As ContactBook)
    Dim texts As New Collection, count As Long, n As Long
    askedAbout = askedAbout & "|" & book.Id & book.Files.TroubleText & "|"
    count = book.Files.CountMissing
    If book.Files.Trouble = "many" Then
        texts.Add "Write the files again"
        texts.Add "Leave it for now"
        texts.Add "Delete these contacts" & IIf(book.AccountId = "", "", ", on the server too")
        n = frmChoose.Ask(count & " contact files of " & book.Name & " are gone. What shall happen?", texts)
    Else
        texts.Add "Leave it for now: it may come back"
        texts.Add "Make it again with all contacts"
        n = IIf(frmChoose.Ask("The folder of " & book.Name & " is not there any more.", texts) = 2, 1, 0)
    End If
    If n = 1 Then
        If Not book.Files.Restore() Then MsgBox "That did not work: " & book.Files.TroubleText & ".", vbExclamation
    ElseIf n = 3 Then
        If MsgBox("Delete " & count & " contacts of " & book.Name & "?", vbYesNo + vbQuestion) <> vbYes Then Exit Sub
        book.Files.AcceptDeletion
        AfterSave book
    End If
    ' (When it happens again, the user is asked again.)
    If book.Files.Trouble = "" Then askedAbout = ""
    ShowSideAgain ""
End Sub

Private Sub mnuOpenFolder_Click()
    Dim book As ContactBook, path As String
    path = library.CardsFolder
    Set book = CurrentBook
    If Not book Is Nothing Then If book.Files.Path <> "" Then path = book.Files.Path
    If Not FolderThere(path) Then MsgBox "The folder " & path & " is not there.", vbExclamation: askedAbout = "": Exit Sub
    Shell "explorer.exe """ & path & """", vbNormalFocus
End Sub

' `quiet`: nobody asked for it, so nothing may come in the way of the user.
Private Sub Synchronize(ByVal quiet As Boolean)
    Dim account As ContactAccount, all As New Collection, report As String, problems As String, text As String, badSignIn As ContactAccount
    Dim selected As String, changes As Long, count As Long
    If busy Then Exit Sub
    count = library.Books.Count
    signInFailed = False
    SyncIn 900
    SetBusy True
    For Each account In library.Accounts
        all.Add account
    Next
    For Each account In all
        If Not library.SyncAccount(account, report) Then
            If leaving Then Exit For
            problems = problems & IIf(problems = "", "", vbCrLf) & account.Name & ": " & library.Problem
            If library.BadSignIn And badSignIn Is Nothing Then Set badSignIn = account
        End If
        text = text & report
        changes = changes + library.CountChanges
    Next
    SetBusy False
    If leaving Then Unload Me: Exit Sub
    signInFailed = Not badSignIn Is Nothing
    If problems = "" Then
        failures = 0
        lastSync = Now
    Else
        ' Without a network: soon again, then less often.
        failures = failures + 1
        SyncIn Choose(IIf(failures > 3, 3, failures), 120, 300, 900)
    End If
    If Not Current Is Nothing Then selected = Current.Item.Id
    If changes > 0 Or library.Books.Count <> count Or Not quiet Then
        ShowSideAgain selected
    Else
        lblStatus.Caption = shown.Count & IIf(shown.Count = 1, " contact", " contacts") & LastTime() & Unsent()
    End If
    If quiet Then
        If problems <> "" Then lblStatus.Caption = "Not synchronized: " & Replace(problems, vbCrLf, "   ")
        Exit Sub
    End If
    text = Replace(text, vbCrLf, "   ")
    lblStatus.Caption = Trim$(text)
    If problems <> "" Then
        MsgBox problems, vbExclamation, "Synchronize"
        If Not badSignIn Is Nothing Then If frmAccount.ChangePassword(library, badSignIn) Then Synchronize False
    End If
End Sub

Private Sub SetBusy(ByVal value As Boolean)
    busy = value
    library.Lively = True
    cmdSync.Enabled = Not value
    cmdStop.Visible = value
    mnuSync.Enabled = Not value
    mnuAddAccount.Enabled = Not value
    mnuPassword.Enabled = Not value
    mnuRemoveAccount.Enabled = Not value
    mnuRemoveBook.Enabled = Not value
    tmrWork.Enabled = value
End Sub

Private Sub cmdStop_Click()
    library.Cancel
End Sub

Private Sub tmrWork_Timer()
    If Not busy Then Exit Sub      ' (one that was on its way)
    If lblStatus.Caption <> ProgressText Then lblStatus.Caption = ProgressText
End Sub

' ----- Menus that are buttons too

Private Sub mnuNew_Click()
    cmdNew_Click
End Sub

Private Sub mnuEdit_Click()
    cmdEdit_Click
End Sub

Private Sub mnuDelete_Click()
    cmdDelete_Click
End Sub

Private Sub mnuSync_Click()
    cmdSync_Click
End Sub

Private Sub mnuExit_Click()
    Unload Me
End Sub

Private Sub mnuAbout_Click()
    MsgBox "WFC Contacts " & App.Major & "." & App.Minor & "." & App.Revision & vbCrLf & _
        "Contacts with CardDAV and vCard 4.0." & vbCrLf & vbCrLf & "The contacts are in" & vbCrLf & library.CardsFolder & vbCrLf & "Accounts and what the synchronization needs are in" & vbCrLf & library.Folder & vbCrLf & vbCrLf & _
        "Free software under the GPL 3, without any warranty.", vbInformation, "About"
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    If Not busy Then Exit Sub
    ' The synchronization ends first; Synchronize unloads the form then.
    leaving = True
    Cancel = True
    library.Cancel
End Sub

Private Sub Form_Unload(Cancel As Integer)
    library.CloseHome
End Sub
