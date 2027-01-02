Attribute VB_Name = "ContactPlaces"
Option Explicit

' The Windows Contacts folder: where it is, what is in it, names for files, and
' how Explorer shows a folder. All names are full paths.

Private Declare Function CreateFileW Lib "kernel32" ( _
    path As Byte, ByVal access As Long, ByVal share As Long, ByVal security As Long, _
    ByVal how As Long, ByVal flags As Long, ByVal template As Long) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal handle As Long) As Long
Private Declare Function GetFileInformationByHandleEx Lib "kernel32" ( _
    ByVal file As Long, ByVal kind As Long, result As Byte, ByVal room As Long) As Long
Private Declare Function SetFileInformationByHandle Lib "kernel32" ( _
    ByVal file As Long, ByVal kind As Long, source As Byte, ByVal size As Long) As Long
Private Declare Function GetFileInformationByHandle Lib "kernel32" (ByVal file As Long, result As Byte) As Long
Private Declare Sub SHChangeNotify Lib "shell32" ( _
    ByVal what As Long, ByVal flags As Long, first As Byte, ByVal second As Long)

Private Declare Sub Sleep Lib "kernel32" (ByVal milliseconds As Long)

Public LivelyFiles As Boolean   ' windows must stay alive while many files are written
Public StopFiles As Boolean     ' ends that; the next look goes on

Private Const NoFile As Long = -1
Private Const ContactsId As String = "{56784854-C6CB-462B-8169-88E350ACB882}"   ' FOLDERID_Contacts

Private Function WidePath(ByVal text As String) As Byte()
    Dim bytes() As Byte
    bytes = text & vbNullChar
    WidePath = bytes
End Function

Private Function LongOf(bytes() As Byte, ByVal at As Long) As Long
    LongOf = bytes(at) + bytes(at + 1) * 256& + bytes(at + 2) * 65536 + (bytes(at + 3) And 127) * 16777216
    If bytes(at + 3) > 127 Then LongOf = LongOf Or &H80000000
End Function

' The Contacts folder of this Windows user, which may have been moved. Windows
' names it only while it is there; when it is not, its entry in the registry
' says where it should be.
Public Function ContactsPlace() As String
    Dim shell As Object, folder As Object, text As String
    On Error Resume Next
    Set shell = CreateObject("Shell.Application")
    Set folder = shell.NameSpace("shell:Contacts")
    If Not folder Is Nothing Then text = folder.Self.Path
    If Not text Like "?:\*" And Left$(text, 2) <> "\\" Then
        text = ""
        Set shell = CreateObject("WScript.Shell")
        text = shell.RegRead("HKCU\Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders\" & ContactsId)
        If text <> "" Then text = shell.ExpandEnvironmentStrings(text)
    End If
    If Not text Like "?:\*" And Left$(text, 2) <> "\\" Then text = PathJoin(Environ$("USERPROFILE"), "Contacts")
    ContactsPlace = text
End Function

' The files of a folder with a stamp each, which changes when the file is
' written. False when not all could be read: then nothing may be taken for gone.
Public Function ListFiles(ByVal path As String, names() As String, stamps() As String, count As Long) As Boolean
    Dim file As Long, name() As Byte, result() As Byte, at As Long, size As Long, problem As Long
    count = 0
    ReDim names(0 To 255)
    ReDim stamps(0 To 255)
    name = WidePath(path)
    file = CreateFileW(name(0), 1, 7, 0, 3, &H2000000, 0)
    If file = NoFile Then Exit Function
    ReDim result(0 To 65535)
    ' (10: FileIdBothDirectoryInfo)
    Do While GetFileInformationByHandleEx(file, 10, result(0), 65536) <> 0
        at = 0
        Do
            If (result(at + 56) And 16) = 0 Then
                If count > UBound(names) Then
                    ReDim Preserve names(0 To count * 2)
                    ReDim Preserve stamps(0 To count * 2)
                End If
                names(count) = PartOf(result, at + 104, LongOf(result, at + 60))
                stamps(count) = StampAt(result, at + 24, at + 40, at + 96, at + 100)
                count = count + 1
            End If
            size = LongOf(result, at)
            at = at + size
        Loop While size <> 0
    Loop
    problem = Err.LastDllError
    CloseHandle file
    ListFiles = problem = 18 Or problem = 0     ' (18: no more files)
End Function

' When it was written, how long it is, and its number on the disk: two files that
' were written at once and exchange their names differ only in that.
Private Function StampAt(bytes() As Byte, ByVal time As Long, ByVal size As Long, ByVal low As Long, ByVal high As Long) As String
    StampAt = Hex$(LongOf(bytes, time + 4)) & "." & Hex$(LongOf(bytes, time)) & "." & Hex$(LongOf(bytes, size)) & "." & _
        Hex$(LongOf(bytes, high)) & "." & Hex$(LongOf(bytes, low))
End Function

' The stamp of one file; "" when it is not there.
Public Function StampOf(ByVal path As String) As String
    Dim name() As Byte, result() As Byte, file As Long, good As Long
    If path = "" Then Exit Function
    name = WidePath(path)
    file = CreateFileW(name(0), &H80, 7, 0, 3, &H2000000, 0)
    If file = NoFile Then Exit Function
    ReDim result(0 To 51)
    good = GetFileInformationByHandle(file, result(0))
    CloseHandle file
    If good = 0 Or (result(0) And 16) <> 0 Then Exit Function
    StampOf = StampAt(result, 20, 36, 48, 44)
End Function

' 1: read only, 2: hidden, 4: system, 128: none of them.
Public Function SetAttributes(ByVal path As String, ByVal value As Long) As Boolean
    Dim file As Long, name() As Byte, facts(0 To 39) As Byte
    name = WidePath(path)
    file = CreateFileW(name(0), &H100, 7, 0, 3, &H2000000, 0)
    If file = NoFile Then Exit Function
    facts(32) = value And 255
    SetAttributes = SetFileInformationByHandle(file, 0, facts(0), 40) <> 0
    CloseHandle file
End Function

' The Id of the address book that a folder belongs to, from its desktop.ini.
Public Function OwnerOf(ByVal path As String) As String
    Dim bytes() As Byte, size As Long, text As String, at As Long
    If Not ReadFileBytes(PathJoin(path, "desktop.ini"), bytes, size) Then Exit Function
    If size < 4 Or size > 65536 Then Exit Function
    If bytes(0) = 255 And bytes(1) = 254 Then
        ReDim Preserve bytes(0 To size - 1)
        text = bytes
    Else
        text = Utf8Text(bytes, 0, size)
    End If
    at = InStr(text, vbLf & "AddressBook=")
    If at > 0 Then OwnerOf = Trim$(Replace(Split(Mid$(text, at + 13) & vbLf, vbLf)(0), vbCr, ""))
End Function

Public Sub WaitShortly(ByVal milliseconds As Long)
    Sleep milliseconds
End Sub

' Lets Explorer show a folder anew.
Public Sub TellExplorer(ByVal path As String)
    Dim name() As Byte
    name = WidePath(path)
    SHChangeNotify &H1000, 5, name(0), 0
    SHChangeNotify &H2000, 5, name(0), 0
End Sub

' A text as a file name without its ending: letters that Windows refuses become
' an underscore, and no more letters than `most`.
Public Function SafeFileName(ByVal text As String, ByVal most As Long, ByVal instead As String) As String
    Dim i As Long, c As Long, out As String, head As String
    For i = 1 To Len(text)
        c = AscW(Mid$(text, i, 1)) And &HFFFF&
        If c < 32 Or c = 127 Then
            out = out & " "
        ElseIf InStr("<>:""/\|?*", ChrW$(c)) > 0 Then
            out = out & "_"
        Else
            out = out & Mid$(text, i, 1)
        End If
    Next
    out = Trim$(out)
    If Len(out) > most Then
        ' (Not through the middle of a letter outside the basic plane.)
        c = AscW(Mid$(out, most, 1)) And &HFFFF&
        out = Left$(out, IIf(c >= &HD800& And c <= &HDBFF&, most - 1, most))
    End If
    Do While Right$(out, 1) = "." Or Right$(out, 1) = " "
        out = Left$(out, Len(out) - 1)
    Loop
    If Replace(Replace(out, "_", ""), ".", "") = "" Then out = instead
    ' The names of devices, with or without an ending.
    head = UCase$(Trim$(Split(out & ".", ".")(0)))
    If InStr(" CON PRN AUX NUL CONIN$ CONOUT$ ", " " & head & " ") > 0 Or head Like "COM#" Or head Like "LPT#" Then out = "_" & out
    SafeFileName = out
End Function
