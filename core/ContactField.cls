VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ContactField"
Option Explicit

' One phone number, mail address, postal address, web page or the like.

Public Label As String          ' "home", "work", "mobile", ... or any text
Public Text As String           ' for an address: its seven parts, see Part
Public Line As WfcDavLine       ' where it comes from; Nothing for a new one

' The parts of a postal address: 0 post office box, 1 apartment, 2 street,
' 3 city, 4 region, 5 postal code, 6 country.
Public Property Get Part(ByVal index As Long) As String
    Dim parts() As String
    parts = Split(Text, vbTab)
    If index <= UBound(parts) Then Part = parts(index)
End Property

Public Property Let Part(ByVal index As Long, ByVal value As String)
    Dim parts() As String
    parts = Split(Text & String$(6, vbTab), vbTab)
    ReDim Preserve parts(0 To 6)
    parts(index) = Replace(value, vbTab, " ")
    Text = Join(parts, vbTab)
End Property

' An address as it stands on a letter.
Public Function AddressText() As String
    Dim one As Variant, out As String, town As String
    For Each one In Array(Part(1), Part(2), Part(0))
        If one <> "" Then out = out & one & vbCrLf
    Next
    town = Trim$(Part(5) & " " & Part(3))
    If Part(4) <> "" Then town = Part(3) & IIf(Part(3) <> "", ", ", "") & Trim$(Part(4) & " " & Part(5))
    If town <> "" Then out = out & town & vbCrLf
    If Part(6) <> "" Then out = out & Part(6) & vbCrLf
    If out <> "" Then AddressText = Left$(out, Len(out) - 2)
End Function
