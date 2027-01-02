VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "ContactsInstaller"
Option Explicit

' What the setup of WFC Contacts asks, and its steps. It installs for the user
' who runs it, so it needs no administrator rights. It deletes only files that
' it has written, by their names, and never the contacts.

Private Declare Function MoveFileExW Lib "kernel32" (source As Byte, target As Byte, ByVal flags As Long) As Long
Private Declare Function CopyFileW Lib "kernel32" (source As Byte, target As Byte, ByVal mustBeNew As Long) As Long
Private Declare Sub SHChangeNotify Lib "shell32" ( _
    ByVal what As Long, ByVal flags As Long, ByVal first As Long, ByVal second As Long)

' install (which also updates and repairs) or remove.
Public Action As String
Public Folder As String
Public Desktop As Boolean           ' a shortcut there
Public Cards As Boolean             ' Explorer offers Contacts for .vcf files
Public Isolated As String
Public RegistryKey As String

Private Const Product As String = "WFC Contacts"
Private Const SetupFile As String = "setup.exe"
Private Const CardType As String = "WfcContacts.vcf"

Private WithEvents wizard As WfcSetup
Private WithEvents work As WfcSetupSteps
Private shell As Object             ' WScript.Shell: shortcuts and the registry
Private oldVersion As String        ' "" when it is not installed
Private workFolder As String
Private unpacked As Long            ' pieces
Private removeMyself As Boolean

Private Sub Class_Initialize()
    Action = "install"
    Cards = True
    Set shell = CreateObject("WScript.Shell")
End Sub

' ----- Places

Private Function UninstallKey() As String
    UninstallKey = IIf(RegistryKey = "", "HKCU\Software\Microsoft\Windows\CurrentVersion\Uninstall", _
        RegistryKey & "\Uninstall") & "\WfcContacts\"
End Function

Private Function ClassesKey() As String
    ClassesKey = IIf(RegistryKey = "", "HKCU\Software\Classes", RegistryKey & "\Classes") & "\"
End Function

' `where` is Programs, the start menu, or Desktop.
Private Function Shortcut(ByVal where As String) As String
    If Isolated <> "" Then
        Shortcut = PathJoin(Isolated, where)
    Else
        Shortcut = shell.SpecialFolders.Item(where)
    End If
    Shortcut = PathJoin(Shortcut, Product & ".lnk")
End Function

Private Function Program() As String
    Program = PathJoin(Folder, "contacts.exe")
End Function

Private Function RunsInstalled() As Boolean
    RunsInstalled = LCase$(ProgramFile()) = LCase$(PathJoin(Folder, SetupFile))
End Function

Private Function ReadKey(ByVal name As String) As String
    On Error Resume Next
    ReadKey = shell.RegRead(name)
End Function

Private Sub LookAround()
    Dim found As String
    oldVersion = ReadKey(UninstallKey & "DisplayVersion")
    found = ReadKey(UninstallKey & "InstallLocation")
    If oldVersion <> "" And found <> "" Then
        ' (One copy for each user, where it is.)
        Folder = found
        If FileThere(Shortcut("Desktop")) Then Desktop = True
        If ReadKey(ClassesKey & CardType & "\") = "" Then Cards = False
    Else
        oldVersion = ""
        If Folder = "" Then Folder = PathJoin(Environ$("LOCALAPPDATA"), "Programs\" & Product)
        Folder = CleanFolder(Folder)
    End If
End Sub

Private Function CleanFolder(ByVal path As String) As String
    path = Trim$(path)
    Do While Right$(path, 1) = "\" And Len(path) > 3
        path = Left$(path, Len(path) - 1)
    Loop
    CleanFolder = path
End Function

Private Function IsWholePath(ByVal path As String) As Boolean
    IsWholePath = Mid$(path, 2, 2) = ":\" Or (Left$(path, 2) = "\\" And InStr(3, path, "\") > 0)
    If InStr(path, """") > 0 Or InStr(path, "/") > 0 Or InStr(path, "\..") > 0 Then IsWholePath = False
End Function

' The program that is running and would have to be replaced, or "".
Private Function InUse() As String
    Dim name As Variant, empty_(0 To 0) As Byte
    For Each name In FileNames()
        If FileThere(PathJoin(Folder, name)) Then
            ' (Windows does not open a running program for writing.)
            If Not WriteBytes(PathJoin(Folder, name), empty_, 0, True) Then InUse = name: Exit Function
        End If
    Next
End Function

Private Function InUseText(ByVal name As String) As String
    InUseText = IIf(name = "contacts.exe", "Contacts is open. Please close it first.", _
        PathJoin(Folder, name) & " is in use. Please close it first.")
End Function

Private Function FileNames() As Variant
    FileNames = Split(PayloadFiles, "|")
End Function

' ----- The wizard

Public Sub Show()
    LookAround
    If Action = "remove" And oldVersion = "" Then
        MsgBox Product & " is not installed for you.", vbInformation, Product & " Setup"
        Exit Sub
    End If
    Set wizard = New WfcSetup
    wizard.ProductName = Product
    wizard.ProductVersion = PayloadVersion
    wizard.Publisher = PayloadPublisher
    wizard.Accent = RGB(18, 98, 122)
    wizard.SideImage = "side"
    wizard.CornerImage = "corner"
    wizard.IconImage = "icon"
    wizard.WelcomeText = "WFC Contacts is an address book. It keeps your contacts on this PC and, if you " & _
        "want, the same as on a CardDAV server." & vbCrLf & vbCrLf & _
        "Setup installs it for you only. It needs no administrator rights and no internet connection."
    wizard.LicenseText = ResourceText("license")
    wizard.LicenseMustAccept = False
    wizard.LicenseNote = "This is free software. You need not accept the license to use it, only to pass it on."
    wizard.OptionsHeading = "What do you want?"
    wizard.AddCheck "options", "desktop", "A shortcut on the &desktop", "There is one in the start menu anyway.", Desktop
    wizard.AddCheck "options", "cards", "Offer Contacts for &vCard files", _
        "For .vcf files, Explorer then has it under ""Open with"". The program that opens them now stays.", Cards
    wizard.ShowFolder = True
    wizard.Folder = Folder
    wizard.SkipPage "action", oldVersion = "" Or Action = "remove"
    wizard.SkipPage "options", oldVersion <> ""
    wizard.SkipPage "license", oldVersion <> ""
    If Action = "remove" Then
        wizard.WelcomeTitle = "Remove " & Product
        wizard.WelcomeText = "This removes WFC Contacts " & oldVersion & " from this PC." & vbCrLf & vbCrLf & KeptText()
    End If
    wizard.Show
End Sub

Private Function KeptText() As String
    KeptText = "Your contacts stay in your Contacts folder, and the accounts in " & PathJoin(Environ$("APPDATA"), "wfc-contacts") & "."
End Function

Private Sub wizard_PageShowing(ByVal page As String)
    Dim way As Long, verb As String
    If oldVersion <> "" Then way = CompareVersions(oldVersion, PayloadVersion)
    If page = "action" Then
        wizard.ClearChoices "action"
        wizard.ActionHeading = Product & " " & oldVersion & " is installed."
        verb = IIf(way < 0, "&Update to " & PayloadVersion, IIf(way = 0, "Re&pair " & PayloadVersion, "&Go back to " & PayloadVersion))
        wizard.AddChoice "action", "install", verb, IIf(way > 0, _
            "The one on this PC is newer. Your contacts stay, but an older version may not understand all it has saved.", _
            "Writes the programs again. Your contacts and accounts stay."), Action = "install"
        wizard.AddChoice "action", "remove", "&Remove " & Product, KeptText(), Action = "remove"
    ElseIf page = "ready" Then
        verb = "&Install"
        If oldVersion <> "" Then verb = IIf(way < 0, "&Update", IIf(way = 0, "Re&pair", "&Go back"))
        If Action = "remove" Then verb = "&Remove"
        wizard.InstallCaption = verb
        wizard.ReadyText = "Setup has all it needs. Press " & Replace(verb, "&", "") & " to begin."
    End If
End Sub

Private Sub wizard_PageLeaving(ByVal page As String, Cancel As Boolean, message As String)
    Dim path As String, name As String
    If page = "options" Then
        path = CleanFolder(wizard.Folder)
        If Not IsWholePath(path) Then
            Cancel = True
            message = "Please give a whole path, for example C:\Programs\" & Product & "."
            Exit Sub
        End If
        ' A folder with other things gets one of its own inside.
        If FolderThere(path) And Not FileThere(PathJoin(path, "contacts.exe")) Then
            If LCase$(Right$(path, Len(Product) + 1)) <> LCase$("\" & Product) Then path = PathJoin(path, Product)
        End If
        Folder = path
        wizard.Folder = path
        Desktop = wizard.IsChecked("desktop")
        Cards = wizard.IsChecked("cards")
    ElseIf page = "action" Then
        Action = wizard.Chosen("action")
    ElseIf page = "ready" Then
        name = InUse()
        If name <> "" Then
            Cancel = True
            message = InUseText(name)
        End If
    End If
End Sub

Private Sub wizard_Summing()
    If Action = "remove" Then
        wizard.AddSummary "Remove", Product & " " & oldVersion
    ElseIf oldVersion = "" Or oldVersion = PayloadVersion Then
        wizard.AddSummary IIf(oldVersion = "", "Install", "Repair"), Product & " " & PayloadVersion
    Else
        wizard.AddSummary "Replace", Product & " " & oldVersion & " with " & PayloadVersion
    End If
    wizard.AddSummary "Folder", Folder
    If Action = "remove" Then
        wizard.AddSummary "Contacts", "They stay in your Contacts folder"
    Else
        wizard.AddSummary "Shortcuts", "Start menu" & IIf(Desktop, " and desktop", "")
        wizard.AddSummary "vCard files", IIf(Cards, "Contacts under ""Open with""", "No change")
    End If
End Sub

Private Sub wizard_Install()
    wizard.Run Steps()
End Sub

Private Sub wizard_Finishing(ByVal result As String, ByVal message As String, title As String, text As String)
    If result = "ok" And Action = "remove" Then
        title = Product & " was removed"
        text = KeptText() & " Delete that folder if you do not want them any more."
    ElseIf result = "ok" Then
        title = Product & " is ready"
        text = "You find it in the start menu. For the command line there is contactctl.exe in " & Folder & "."
        wizard.RunCaption = "&Open Contacts"
    ElseIf result = "failed" Then
        title = Product & IIf(Action = "remove", " was not removed", " was not installed")
        text = message
    End If
End Sub

Private Sub wizard_RunNow()
    If Isolated = "" Then OpenWithWindows Program
End Sub

Private Sub wizard_Closed(ByVal result As String)
    RemoveMyselfLater
End Sub

' ----- The work

Public Function RunSilent(ByVal quiet As WfcSetupQuiet) As Long
    LookAround
    If Action = "remove" And oldVersion = "" Then
        quiet.Tell Product & " is not installed; there is nothing to remove.", True
    ElseIf Not IsWholePath(Folder) Then
        quiet.Tell "This is not a whole path: " & Folder, False
        RunSilent = 3
    Else
        If quiet.Run(Steps()) <> "ok" Then RunSilent = 1
        RemoveMyselfLater
    End If
End Function

Private Function Steps() As WfcSetupSteps
    Set work = New WfcSetupSteps
    work.AddTask "check", "Looking whether Contacts is open", 1, True
    If Action = "remove" Then
        work.AddTask "links", "Removing the shortcuts and entries", 2
        work.AddTask "delete", "Removing the programs", 2
    Else
        workFolder = MakeWorkFolder("wfc-contacts-setup")
        unpacked = 0
        work.AddTask "carried", "Unpacking", 40, True
        work.AddCommand "unpack", "Unpacking", 4, QuoteArgument(Environ$("SystemRoot") & "\System32\tar.exe") & _
            " -xf " & QuoteArgument(PathJoin(workFolder, "files.zip")) & " -C " & QuoteArgument(workFolder), True
        work.AddTask "copy", "Writing the programs", 4
        work.AddTask "link", "Making the shortcuts", 2
        work.AddTask "register", "Telling Windows", 2
    End If
    Set Steps = work
End Function

Private Sub work_Task(ByVal key As String, ok As Boolean, message As String)
    Dim name As String
    ' (The message of a step that goes wrong in Windows itself.)
    On Error GoTo Wrong
    Select Case key
        Case "carried"
            ' (A piece at a time, so that the window lives.)
            unpacked = unpacked + 1
            ok = False
            If workFolder <> "" Then ok = SaveResourcePart("files", unpacked, PathJoin(workFolder, "files.zip"))
            message = "The programs could not be unpacked in the temporary folder. Is the disk full?"
            If ok And unpacked < ResourceParts("files") Then work.DoAgain unpacked / ResourceParts("files")
        Case "check"
            name = InUse()
            ok = name = ""
            message = InUseText(name)
        Case "copy": CopyFiles ok, message
        Case "link"
            MakeShortcut Shortcut("Programs")
            If Desktop Then MakeShortcut Shortcut("Desktop") Else RemoveFile Shortcut("Desktop")
            ok = FileThere(Shortcut("Programs"))
            message = "The shortcut in the start menu could not be made."
        Case "register"
            Register
            ok = ReadKey(UninstallKey & "DisplayVersion") = PayloadVersion
            message = "Windows did not take the entry for its list of programs."
        Case "links": RemoveLinks
            ok = True
        Case "delete": DeleteFiles ok, message
    End Select
    Exit Sub
Wrong:
    ok = False
    message = "Windows did not allow this step: " & Err.Description
End Sub

Private Sub work_StepEnded(ByVal key As String, ByVal exitCode As Long, ByVal text As String, _
        ok As Boolean, message As String)
    If Not ok Then message = "The programs could not be unpacked: " & text
End Sub

Private Sub work_Ended(ByVal result As String, ByVal message As String)
    If workFolder <> "" Then RemoveWorkFolder workFolder
    workFolder = ""
End Sub

Private Sub CopyFiles(ok As Boolean, message As String)
    Dim name As Variant, source() As Byte, target() As Byte
    ok = MakeFolder(Folder)
    message = "The folder could not be made: " & Folder
    If Not ok Then Exit Sub
    For Each name In FileNames()
        source = Wide(PathJoin(workFolder, name))
        target = Wide(PathJoin(Folder, name))
        ' (Over the old one, from another disk too, and written before it goes on.)
        ok = MoveFileExW(source(0), target(0), 11) <> 0
        message = "This file could not be written: " & PathJoin(Folder, name)
        If Not ok Then Exit Sub
    Next
    If RunsInstalled() Then Exit Sub
    source = Wide(ProgramFile())
    target = Wide(PathJoin(Folder, SetupFile))
    ok = CopyFileW(source(0), target(0), 0) <> 0
    message = "This file could not be written: " & PathJoin(Folder, SetupFile)
    ' (What a browser noted about the download: Windows would ask at the removal.)
    If ok Then RemoveFile PathJoin(Folder, SetupFile) & ":Zone.Identifier"
End Sub

Private Sub MakeShortcut(ByVal path As String)
    Dim link As Object
    MakeFolder ParentFolder(path)
    Set link = shell.CreateShortcut(path)
    link.TargetPath = Program
    link.WorkingDirectory = Folder
    link.Description = "Address book"
    link.Save
End Sub

Private Sub Register()
    Dim command As String, entry As String
    command = """" & PathJoin(Folder, SetupFile) & """ /remove"
    If Isolated <> "" Then command = command & " ""/isolated:" & Isolated & """ ""/registry:" & RegistryKey & """"
    entry = UninstallKey
    shell.RegWrite entry & "DisplayName", Product, "REG_SZ"
    shell.RegWrite entry & "DisplayIcon", Program, "REG_SZ"
    shell.RegWrite entry & "Publisher", PayloadPublisher, "REG_SZ"
    shell.RegWrite entry & "InstallLocation", Folder, "REG_SZ"
    shell.RegWrite entry & "UninstallString", command, "REG_SZ"
    shell.RegWrite entry & "QuietUninstallString", command & " /silent", "REG_SZ"
    shell.RegWrite entry & "EstimatedSize", PayloadKilobytes, "REG_DWORD"
    shell.RegWrite entry & "NoModify", 1, "REG_DWORD"
    shell.RegWrite entry & "NoRepair", 1, "REG_DWORD"
    shell.RegWrite entry & "DisplayVersion", PayloadVersion, "REG_SZ"
    If Cards Then
        entry = ClassesKey & CardType & "\"
        shell.RegWrite entry, "vCard file", "REG_SZ"
        shell.RegWrite entry & "DefaultIcon\", """" & Program & """,0", "REG_SZ"
        shell.RegWrite entry & "shell\open\command\", """" & Program & """ ""%1""", "REG_SZ"
        shell.RegWrite entry & "shell\open\FriendlyAppName", Product, "REG_SZ"
        shell.RegWrite ClassesKey & ".vcf\OpenWithProgids\" & CardType, "", "REG_SZ"
    End If
    SHChangeNotify &H8000000, 0, 0, 0
End Sub

Private Sub RemoveKey(ByVal name As String)
    On Error Resume Next
    shell.RegDelete name
End Sub

Private Sub RemoveLinks()
    Dim one As Variant
    RemoveFile Shortcut("Programs")
    RemoveFile Shortcut("Desktop")
    ' (A key goes only after those in it. `.vcf` belongs to others too.)
    RemoveKey ClassesKey & ".vcf\OpenWithProgids\" & CardType
    For Each one In Array("shell\open\command\", "shell\open\", "shell\", "DefaultIcon\", "")
        RemoveKey ClassesKey & CardType & "\" & one
    Next
    SHChangeNotify &H8000000, 0, 0, 0
End Sub

Private Sub DeleteFiles(ok As Boolean, message As String)
    Dim name As Variant
    ok = True
    For Each name In FileNames()
        If FileThere(PathJoin(Folder, name)) Then
            If Not RemoveFile(PathJoin(Folder, name)) Then
                ok = False
                message = "This file could not be removed: " & PathJoin(Folder, name)
                Exit Sub
            End If
        End If
    Next
    ' (Last: until here Windows still offers the removal.)
    RemoveKey UninstallKey
    removeMyself = True
End Sub

' A running program cannot delete itself, so a hidden cmd.exe does it when
' this one has ended. It takes the folder only if nothing else is in it.
Private Sub RemoveMyselfLater()
    If Not removeMyself Then Exit Sub
    removeMyself = False
    SetVariable "WFC_CONTACTS_OLD", Folder
    shell.Run "cmd.exe /d /c cd /d ""%SystemRoot%"" & for /l %i in (1,1,60) do " & _
        "(del /f /q ""%WFC_CONTACTS_OLD%\" & SetupFile & """ 2>nul & " & _
        "if exist ""%WFC_CONTACTS_OLD%\" & SetupFile & """ (ping -n 2 127.0.0.1 >nul) " & _
        "else (rd ""%WFC_CONTACTS_OLD%"" 2>nul & exit))", 0, False
End Sub
