Attribute VB_Name = "InstallerMain"
Option Explicit

' The setup of WFC Contacts.
'   wfc-contacts-setup.exe                       the wizard
'   wfc-contacts-setup.exe /remove               the wizard, to remove it
'   wfc-contacts-setup.exe /silent [/remove] [/folder:<path>] [/desktop] [/novcf] [/log:<file>]
' Exit codes of a silent setup: 0 done, 1 failed, 3 a wrong option.
' /isolated:<folder> and /registry:<key> are for the tests: shortcuts and
' entries go there, and the PC stays as it is.

Private installer As ContactsInstaller

Sub Main()
    Dim one As Variant, word As String, name As String, value As String, at As Long
    Dim quiet As New WfcSetupQuiet, silent As Boolean, wrong As String
    Set installer = New ContactsInstaller
    For Each one In SplitArguments(Command$)
        word = CStr(one)
        ' (--ui-script and the like are for the WFC runtime; tests use them.)
        If Left$(word, 2) = "--" Then Exit For
        at = InStr(word, ":")
        name = LCase$(word)
        value = ""
        If at > 0 Then
            name = LCase$(Left$(word, at - 1))
            value = Mid$(word, at + 1)
        End If
        Select Case name
            Case "/silent": silent = True
            Case "/remove": installer.Action = "remove"
            Case "/folder": installer.Folder = value
            Case "/desktop": installer.Desktop = True
            Case "/novcf": installer.Cards = False
            Case "/log": quiet.LogFile = value
            Case "/isolated": installer.Isolated = value
            Case "/registry": installer.RegistryKey = value
            Case Else
                If wrong = "" Then wrong = word
        End Select
    Next
    If silent Then
        If quiet.LogFile = "" Then quiet.LogFile = PathJoin(PlainPath(Environ$("TEMP")), "WFC Contacts setup.log")
        RemoveFile quiet.LogFile
        If wrong <> "" Then
            AppendText quiet.LogFile, "Not known: " & wrong & vbCrLf
            EndWithCode 3
        End If
        EndWithCode installer.RunSilent(quiet)
    ElseIf wrong <> "" Then
        MsgBox "This option is not known: " & wrong & vbCrLf & vbCrLf & _
            "/silent  /remove  /folder:<path>  /desktop  /novcf  /log:<file>", vbExclamation, "WFC Contacts Setup"
        EndWithCode 3
    Else
        installer.Show
    End If
End Sub
