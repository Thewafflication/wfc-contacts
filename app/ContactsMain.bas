Attribute VB_Name = "ContactsMain"
Option Explicit

Private Declare Function GetModuleFileNameW Lib "kernel32" ( _
    ByVal module As Long, path As Byte, ByVal size As Long) As Long
Private Declare Function ExtractIconExW Lib "shell32" ( _
    path As Byte, ByVal index As Long, large As Long, small As Long, ByVal count As Long) As Long
Private Declare Function SendMessageA Lib "user32" ( _
    ByVal window As Long, ByVal message As Long, ByVal first As Long, ByVal second As Long) As Long

' contacts: the address book with windows.
'   contacts [file.vcf]       imports the file

Sub Main()
    Dim library As New ContactLibrary, name As String
    library.Lively = True
    If Not library.OpenHome(library.DefaultHome()) Then
        MsgBox library.Problem, vbExclamation, "Contacts"
        Exit Sub
    End If
    name = Trim$(CommandText())
    If Left$(name, 1) = """" Then name = Split(name, """")(1)
    If LCase$(Right$(name, 4)) <> ".vcf" Then name = ""
    frmMain.Start library, name
End Sub

' Asks for a file. (The tests cannot answer that window, so they give the name
' in the environment.)
Public Function PickFile(ByVal dialog As Object, ByVal saving As Boolean, ByVal title As String, ByVal filter As String) As String
    PickFile = Environ$("WFC_CONTACTS_TEST_FILE")
    If PickFile <> "" Then Exit Function
    On Error GoTo Cancelled
    dialog.CancelError = True
    dialog.DialogTitle = title
    dialog.Filter = filter
    dialog.FileName = ""
    If saving Then
        dialog.DefaultExt = "vcf"
        dialog.Flags = 2 Or 4           ' ask before overwriting, no read-only box
        dialog.ShowSave
    Else
        dialog.Flags = 4 Or &H1000      ' the file must be there
        dialog.ShowOpen
    End If
    PickFile = dialog.FileName
Cancelled:
End Function

' ----- What a card looks like as text

Public Function FieldNames() As Variant
    FieldNames = Array("TEL", "EMAIL", "ADR", "URL", "IMPP")
End Function

Public Function FieldTitle(ByVal name As String) As String
    Select Case name
        Case "TEL": FieldTitle = "Phone"
        Case "EMAIL": FieldTitle = "E-mail"
        Case "ADR": FieldTitle = "Address"
        Case "URL": FieldTitle = "Web page"
        Case "IMPP": FieldTitle = "Messenger"
    End Select
End Function

Public Function FieldLine(ByVal name As String, ByVal field As ContactField, ByVal between As String) As String
    Dim text As String
    text = field.Text
    If name = "ADR" Then text = Replace(field.AddressText(), vbCrLf, between)
    FieldLine = FieldTitle(name) & IIf(field.Label = "", "", ", " & field.Label) & ":  " & text
End Function

Public Function PlaceOfWork(ByVal card As ContactCard) As String
    Dim one As Variant
    For Each one In Array(card.Text("TITLE"), card.Department, card.Organization)
        If one <> "" And one <> card.DisplayName Then PlaceOfWork = PlaceOfWork & IIf(PlaceOfWork = "", "", ", ") & one
    Next
End Function

Public Function DetailsOf(ByVal card As ContactCard) As String
    Dim name As Variant, field As ContactField, out As String
    For Each name In FieldNames()
        For Each field In card.Fields(name)
            out = out & FieldLine(name, field, vbCrLf & "      ") & vbCrLf
        Next
    Next
    out = out & vbCrLf
    AddDetail out, "Nickname", card.TextList("NICKNAME")
    AddDetail out, "Birthday", card.DateOf("BDAY")
    AddDetail out, "Anniversary", card.DateOf(IIf(card.Version = "4.0", "ANNIVERSARY", "X-ANNIVERSARY"))
    AddDetail out, "Categories", card.TextList("CATEGORIES")
    If card.Text("NOTE") <> "" Then out = out & vbCrLf & card.Text("NOTE") & vbCrLf
    Do While Left$(out, 2) = vbCrLf
        out = Mid$(out, 3)
    Loop
    DetailsOf = out
End Function

Private Sub AddDetail(out As String, ByVal title As String, ByVal text As String)
    If text <> "" Then out = out & title & ":  " & text & vbCrLf
End Sub

' ----- Photos

Public Function PictureKind(bytes() As Byte, ByVal size As Long) As String
    If size < 8 Then Exit Function
    If bytes(0) = &HFF And bytes(1) = &HD8 Then PictureKind = "jpeg"
    If bytes(0) = &H89 And bytes(1) = &H50 Then PictureKind = "png"
    If bytes(0) = &H47 And bytes(1) = &H49 Then PictureKind = "gif"
    If bytes(0) = &H42 And bytes(1) = &H4D Then PictureKind = "bmp"
End Function

Public Function ShowPhoto(ByVal card As ContactCard, ByVal target As Image) As Boolean
    Dim bytes() As Byte, size As Long, kind As String
    If Not card.Photo(bytes, size, kind) Then Exit Function
    If kind <> "" Then ShowPhoto = ShowPicture(bytes, size, kind, target)
End Function

' Writes a picture in another format, "bmp" or "jpeg", and no side longer than
' `most` dots. Windows Image Acquisition does it, a part of Windows.
Public Function ConvertPicture(ByVal source As String, ByVal target As String, ByVal kind As String, ByVal most As Long) As Boolean
    Dim image_ As Object, process As Object
    On Error GoTo Failed
    Set image_ = CreateObject("WIA.ImageFile")
    image_.LoadFile source
    Set process = CreateObject("WIA.ImageProcess")
    If image_.Width > most Or image_.Height > most Then
        process.Filters.Add process.FilterInfos("Scale").FilterID
        process.Filters(1).Properties("MaximumWidth").Value = most
        process.Filters(1).Properties("MaximumHeight").Value = most
    End If
    process.Filters.Add process.FilterInfos("Convert").FilterID
    process.Filters(process.Filters.Count).Properties("FormatID").Value = _
        IIf(kind = "bmp", "{B96B3CAB-0728-11D3-9D7B-0000F81EF32E}", "{B96B3CAE-0728-11D3-9D7B-0000F81EF32E}")
    Set image_ = process.Apply(image_)
    image_.SaveFile target
    ConvertPicture = FileThere(target)
Failed:
End Function

' Shows a picture with its own proportions, in the room that Image has.
Public Function ShowPicture(bytes() As Byte, ByVal size As Long, ByVal kind As String, ByVal target As Image) As Boolean
    Dim name As String, picture As StdPicture, room As Single, other As String
    name = PathJoin(Environ$("TEMP"), "wfc-contacts-" & NewUuid() & "." & kind)
    If Not WriteFileBytes(name, bytes, size) Then Exit Function
    On Error Resume Next
    If kind = "png" Then
        ' (LoadPicture knows no PNG.)
        other = name & ".bmp"
        If ConvertPicture(name, other, "bmp", 400) Then RemoveFile name: name = other
    End If
    Set picture = LoadPicture(name)
    RemoveFile name
    If picture Is Nothing Then Exit Function
    If picture.Width <= 0 Or picture.Height <= 0 Then Exit Function
    room = Val(target.Tag)
    If room = 0 Then room = target.Width: target.Tag = CStr(room)
    target.Stretch = True
    If picture.Width > picture.Height Then
        target.Width = room
        target.Height = room * picture.Height / picture.Width
    Else
        target.Height = room
        target.Width = room * picture.Width / picture.Height
    End If
    Set target.Picture = picture
    ShowPicture = Err.Number = 0
End Function

' The icon of the .exe in the window, in both sizes. (A form itself reads only
' icons with hard edges.)
Public Sub UseProgramIcon(ByVal window As Long)
    Dim path(0 To 2079) As Byte, large(0 To 1) As Long, small(0 To 1) As Long
    ' (A handle has 64 bits, and Windows uses 32 of them.)
    If GetModuleFileNameW(0, path(0), 1040) = 0 Then Exit Sub
    ExtractIconExW path(0), 0, large(0), small(0), 1
    If large(0) <> 0 Then SendMessageA window, &H80, 1, large(0)
    If small(0) <> 0 Then SendMessageA window, &H80, 0, small(0)
End Sub
