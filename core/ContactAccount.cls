VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ContactAccount"
Option Explicit

' An account on a CardDAV server. The password is in the file only as DPAPI
' gives it: nobody but this Windows user on this PC can open it.

Public Id As String
Public Name As String           ' what the user typed: an address
Public Start As String          ' the web address that discovery found
Public UserName As String
Public Hosts As String          ' that the user has agreed to, with spaces
Private protectedText As String

Public Property Get HasPassword() As Boolean
    HasPassword = UnprotectSecret(protectedText) <> ""
End Property

Public Function SetPassword(ByVal password As String) As Boolean
    protectedText = ProtectSecret(password)
    SetPassword = protectedText <> ""
End Function

Public Function NewClient(ByVal lively As Boolean) As WfcDavClient
    Dim one As Variant
    Set NewClient = New WfcDavClient
    Set NewClient.Transport = New WfcDavWinHttp
    NewClient.Transport.WaitLively = lively
    NewClient.Service = "carddav"
    NewClient.UserName = UserName
    NewClient.Password = UnprotectSecret(protectedText)
    For Each one In Split(Hosts, " ")
        If one <> "" Then NewClient.TrustHost one
    Next
End Function

Public Function Load(ByVal path As String) As Boolean
    Dim line_ As Variant, at As Long, value As String
    For Each line_ In Split(Replace(ReadFileText(path), vbCr, ""), vbLf)
        at = InStr(line_, "=")
        If at > 0 Then
            value = Mid$(line_, at + 1)
            Select Case Left$(line_, at - 1)
                Case "name": Name = value
                Case "start": Start = value
                Case "user": UserName = value
                Case "hosts": Hosts = value
                Case "password": protectedText = value
            End Select
        End If
    Next
    Load = Start <> ""
End Function

Public Function Save(ByVal path As String) As Boolean
    Save = WriteFileText(path, "name=" & Name & vbLf & "start=" & Start & vbLf & "user=" & UserName & vbLf & _
        "hosts=" & Hosts & vbLf & "password=" & protectedText & vbLf)
End Function
