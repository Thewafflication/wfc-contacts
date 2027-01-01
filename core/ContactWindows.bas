Attribute VB_Name = "ContactWindows"
Option Explicit

' What the programs need of Windows besides lib/wfc-dav/WfcDavWindows.bas.

Private Declare Function NormalizeString Lib "normaliz" ( _
    ByVal form As Long, source As Byte, ByVal letters As Long, result As Byte, ByVal room As Long) As Long
Private Declare Sub GetSystemTime Lib "kernel32" (result As Byte)
Private Declare Function GetStdHandle Lib "kernel32" (ByVal which As Long) As Long
Private Declare Function GetConsoleMode Lib "kernel32" (ByVal handle As Long, mode As Long) As Long
Private Declare Function SetConsoleMode Lib "kernel32" (ByVal handle As Long, ByVal mode As Long) As Long
Private Declare Function ReadConsoleW Lib "kernel32" ( _
    ByVal handle As Long, result As Byte, ByVal letters As Long, done As Long, ByVal control As Long) As Long
Private Declare Function ReadFile Lib "kernel32" ( _
    ByVal file As Long, bytes As Byte, ByVal size As Long, done As Long, ByVal overlapped As Long) As Long
Private Declare Function WriteConsoleW Lib "kernel32" ( _
    ByVal handle As Long, text As Byte, ByVal letters As Long, done As Long, ByVal reserved As Long) As Long
Private Declare Function WriteFile Lib "kernel32" ( _
    ByVal file As Long, bytes As Byte, ByVal size As Long, done As Long, ByVal overlapped As Long) As Long
Private Declare Function GetCurrentProcessId Lib "kernel32" () As Long
Private Declare Function OpenProcess Lib "kernel32" (ByVal access As Long, ByVal inherit As Long, ByVal id As Long) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal handle As Long) As Long
Private Declare Function NtQueryInformationProcess Lib "ntdll" ( _
    ByVal process As Long, ByVal what As Long, result As Byte, ByVal room As Long, size As Long) As Long
Private Declare Sub ExitProcess Lib "kernel32" (ByVal code As Long)

' Small letters without accents, to sort and to search.
Public Function FoldText(ByVal text As String) As String
    Dim source() As Byte, result() As Byte, size As Long, i As Long, n As Long, c As Long
    text = LCase$(text)
    FoldText = text
    If text = "" Or Not text Like "*[!" & Chr$(1) & "-" & Chr$(127) & "]*" Then Exit Function
    source = text
    ReDim result(0 To (UBound(source) + 1) * 4 + 15)
    size = NormalizeString(2, source(0), (UBound(source) + 1) \ 2, result(0), (UBound(result) + 1) \ 2)
    If size <= 0 Then Exit Function
    For i = 0 To size - 1
        c = result(i * 2) + result(i * 2 + 1) * 256&
        If c < &H300 Or c > &H36F Then
            result(n) = result(i * 2)
            result(n + 1) = result(i * 2 + 1)
            n = n + 2
        End If
    Next
    If n = 0 Then Exit Function
    ReDim Preserve result(0 To n - 1)
    FoldText = result
End Function

' The arguments of the program. (Command$ gives a question mark for a letter
' that is not in the code page of Windows; then Windows is asked itself.)
Public Function CommandText() As String
    Dim process As Long, room(0 To 65599) As Byte, size As Long, text As String, at As Long
    CommandText = Command$
    If InStr(CommandText, "?") = 0 Then Exit Function
    process = OpenProcess(&H1000&, 0, GetCurrentProcessId())
    If process = 0 Then Exit Function
    If NtQueryInformationProcess(process, 60, room(0), 65600, size) = 0 Then
        ' A UNICODE_STRING (16 bytes in a program of 64 bits) and its text.
        at = IIf(size > 16 And room(4) = 0 And room(5) = 0 And room(6) = 0 And room(7) = 0, 16, 8)
        text = WideText(room, at, CLng(room(0)) + CLng(room(1)) * 256)
        If Left$(text, 1) = """" Then at = InStr(2, text, """") + 1 Else at = InStr(text & " ", " ")
        If Not LCase$(Left$(text, at)) Like "*wfc.exe*" Then CommandText = Trim$(Mid$(text, at + 1))
    End If
    CloseHandle process
End Function

Private Function WideText(room() As Byte, ByVal at As Long, ByVal size As Long) As String
    Dim wide() As Byte, i As Long
    If size = 0 Then Exit Function
    ReDim wide(0 To size - 1)
    For i = 0 To size - 1
        wide(i) = room(at + i)
    Next
    WideText = wide
End Function

' The time in UTC as 20261231T235959Z.
Public Function UtcStamp() As String
    Dim t(0 To 15) As Byte, i As Long
    GetSystemTime t(0)
    UtcStamp = Format$(t(0) + t(1) * 256&, "0000")
    For i = 2 To 12 Step 2
        If i <> 4 Then UtcStamp = UtcStamp & Format$(t(i), "00")    ' (4: the day of the week)
        If i = 6 Then UtcStamp = UtcStamp & "T"
    Next
    UtcStamp = UtcStamp & "Z"
End Function

' A line of the console or of a pipe. On a console the letters do not show.
Public Function ReadSecretLine() As String
    Dim handle As Long, mode As Long, bytes() As Byte, done As Long, text As String, one(0 To 0) As Byte
    Dim out As New WfcDavBuffer
    handle = GetStdHandle(-10)
    If GetConsoleMode(handle, mode) <> 0 Then
        SetConsoleMode handle, (mode And Not 4) Or 3
        ReDim bytes(0 To 2047)
        If ReadConsoleW(handle, bytes(0), 1024, done, 0) <> 0 And done > 0 Then
            ReDim Preserve bytes(0 To done * 2 - 1)
            text = bytes
        End If
        SetConsoleMode handle, mode
    Else
        Do While ReadFile(handle, one(0), 1, done, 0) <> 0
            If done = 0 Or one(0) = 10 Then Exit Do
            out.AddByte one(0)
        Loop
        text = out.Text()
    End If
    ReadSecretLine = Replace(Replace(text, vbCr, ""), vbLf, "")
End Function

' Writes a line at once. (What `Print` still holds is lost in EndWithCode.)
Public Sub TellLine(ByVal text As String)
    TellPart text & vbLf
End Sub

' To the console in letters, to a file or another program as UTF-8.
Public Sub TellPart(ByVal text As String)
    Dim handle As Long, mode As Long, bytes() As Byte, done As Long, at As Long
    text = Replace(Replace(text, vbCr, ""), vbLf, vbCrLf)
    If text = "" Then Exit Sub
    handle = GetStdHandle(-11)
    If GetConsoleMode(handle, mode) <> 0 Then
        For at = 1 To Len(text) Step 8000
            bytes = Mid$(text, at, 8000)
            WriteConsoleW handle, bytes(0), (UBound(bytes) + 1) \ 2, done, 0
        Next
    Else
        bytes = Utf8Bytes(text)
        WriteFile handle, bytes(0), UBound(bytes) + 1, done, 0
    End If
End Sub

Public Sub EndWithCode(ByVal code As Long)
    ExitProcess code
End Sub
