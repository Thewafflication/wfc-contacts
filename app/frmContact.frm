VERSION 5.00
Begin VB.Form frmContact
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Contact"
   ClientHeight    =   7500
   ClientWidth     =   10800
   BeginProperty Font
      Name            =   "Segoe UI"
      Size            =   9
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   KeyPreview      =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ShowInTaskbar   =   0   'False
   ScaleHeight     =   7500
   ScaleWidth      =   10800
   StartUpPosition =   1
   Begin VB.Label lblFirst
      Caption         =   "&First name"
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
      Left            =   150
      TabIndex        =   0
      Top             =   195
      UseMnemonic     =   -1  'True
      Width           =   1350
   End
   Begin VB.TextBox txtFirst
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
      Left            =   1500
      TabIndex        =   1
      Top             =   150
      Width           =   3700
   End
   Begin VB.Label lblMiddle
      Caption         =   "&Middle names"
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
      Left            =   150
      TabIndex        =   2
      Top             =   615
      UseMnemonic     =   -1  'True
      Width           =   1350
   End
   Begin VB.TextBox txtMiddle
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
      Left            =   1500
      TabIndex        =   3
      Top             =   570
      Width           =   3700
   End
   Begin VB.Label lblLast
      Caption         =   "&Last name"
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
      Left            =   150
      TabIndex        =   4
      Top             =   1035
      UseMnemonic     =   -1  'True
      Width           =   1350
   End
   Begin VB.TextBox txtLast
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
      Left            =   1500
      TabIndex        =   5
      Top             =   990
      Width           =   3700
   End
   Begin VB.Label lblBefore
      Caption         =   "Title before"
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
      Left            =   150
      TabIndex        =   6
      Top             =   1455
      UseMnemonic     =   0   'False
      Width           =   1350
   End
   Begin VB.TextBox txtBefore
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
      Left            =   1500
      TabIndex        =   7
      Top             =   1410
      Width           =   3700
   End
   Begin VB.Label lblAfter
      Caption         =   "Title after"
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
      Left            =   150
      TabIndex        =   8
      Top             =   1875
      UseMnemonic     =   0   'False
      Width           =   1350
   End
   Begin VB.TextBox txtAfter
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
      Left            =   1500
      TabIndex        =   9
      Top             =   1830
      Width           =   3700
   End
   Begin VB.Label lblShown
      Caption         =   "&Shown as"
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
      Left            =   150
      TabIndex        =   10
      Top             =   2295
      UseMnemonic     =   -1  'True
      Width           =   1350
   End
   Begin VB.TextBox txtShown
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
      Left            =   1500
      TabIndex        =   11
      Top             =   2250
      Width           =   3700
   End
   Begin VB.CheckBox chkCompany
      Caption         =   "This is a company, not a person"
      BeginProperty Font
         Name            =   "Segoe UI"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   1500
      TabIndex        =   12
      Top             =   2670
      Width           =   3700
   End
   Begin VB.Label lblOrganization
      Caption         =   "&Organization"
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
      Left            =   150
      TabIndex        =   13
      Top             =   3135
      UseMnemonic     =   -1  'True
      Width           =   1350
   End
   Begin VB.TextBox txtOrganization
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
      Left            =   1500
      TabIndex        =   14
      Top             =   3090
      Width           =   3700
   End
   Begin VB.Label lblDepartment
      Caption         =   "Department"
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
      Left            =   150
      TabIndex        =   15
      Top             =   3555
      UseMnemonic     =   0   'False
      Width           =   1350
   End
   Begin VB.TextBox txtDepartment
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
      Left            =   1500
      TabIndex        =   16
      Top             =   3510
      Width           =   3700
   End
   Begin VB.Label lblJob
      Caption         =   "&Job title"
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
      Left            =   150
      TabIndex        =   17
      Top             =   3975
      UseMnemonic     =   -1  'True
      Width           =   1350
   End
   Begin VB.TextBox txtJob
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
      Left            =   1500
      TabIndex        =   18
      Top             =   3930
      Width           =   3700
   End
   Begin VB.Label lblNickname
      Caption         =   "Nickname"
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
      Left            =   150
      TabIndex        =   19
      Top             =   4395
      UseMnemonic     =   0   'False
      Width           =   1350
   End
   Begin VB.TextBox txtNickname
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
      Left            =   1500
      TabIndex        =   20
      Top             =   4350
      Width           =   3700
   End
   Begin VB.Label lblBirthday
      Caption         =   "&Birthday"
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
      Left            =   150
      TabIndex        =   21
      Top             =   4815
      UseMnemonic     =   -1  'True
      Width           =   1350
   End
   Begin VB.TextBox txtBirthday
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
      Left            =   1500
      TabIndex        =   22
      Top             =   4770
      Width           =   3700
   End
   Begin VB.Label lblAnniversary
      Caption         =   "Anniversary"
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
      Left            =   150
      TabIndex        =   23
      Top             =   5235
      UseMnemonic     =   0   'False
      Width           =   1350
   End
   Begin VB.TextBox txtAnniversary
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
      Left            =   1500
      TabIndex        =   24
      Top             =   5190
      Width           =   3700
   End
   Begin VB.Label lblCategories
      Caption         =   "Categories"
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
      Left            =   150
      TabIndex        =   25
      Top             =   5655
      UseMnemonic     =   0   'False
      Width           =   1350
   End
   Begin VB.TextBox txtCategories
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
      Left            =   1500
      TabIndex        =   26
      Top             =   5610
      Width           =   3700
   End
   Begin VB.Label lblDates
      Caption         =   "Dates are written 1985-04-12, or --04-12."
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
      Left            =   1500
      TabIndex        =   27
      Top             =   6030
      UseMnemonic     =   0   'False
      Width           =   3700
      ForeColor       =   &H00808080&
   End
   Begin VB.Label lblFields
      Caption         =   "&Phones, mail, addresses, web pages"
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
      Left            =   5500
      TabIndex        =   28
      Top             =   150
      UseMnemonic     =   -1  'True
      Width           =   5000
   End
   Begin VB.ListBox lstFields
      BeginProperty Font
         Name            =   "Segoe UI"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2100
      Left            =   5500
      TabIndex        =   29
      Top             =   420
      Width           =   5100
      IntegralHeight  =   0   'False
   End
   Begin VB.CommandButton cmdAddField
      Caption         =   "&Add..."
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
      Left            =   5500
      TabIndex        =   30
      Top             =   2580
      Width           =   1200
   End
   Begin VB.CommandButton cmdEditField
      Caption         =   "Chan&ge..."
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
      Left            =   6760
      TabIndex        =   31
      Top             =   2580
      Width           =   1200
   End
   Begin VB.CommandButton cmdRemoveField
      Caption         =   "&Remove"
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
      Left            =   8020
      TabIndex        =   32
      Top             =   2580
      Width           =   1200
   End
   Begin VB.Label lblNote
      Caption         =   "N&ote"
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
      Left            =   5500
      TabIndex        =   33
      Top             =   3120
      UseMnemonic     =   -1  'True
      Width           =   5000
   End
   Begin VB.TextBox txtNote
      BeginProperty Font
         Name            =   "Segoe UI"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1500
      Left            =   5500
      TabIndex        =   34
      Top             =   3390
      Width           =   5100
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
   End
   Begin VB.Image imgPhoto
      Height          =   1500
      Left            =   5500
      Top             =   5040
      Width           =   1500
      BorderStyle     =   1  'Fixed Single
      Stretch         =   -1  'True
   End
   Begin VB.CommandButton cmdPhoto
      Caption         =   "P&hoto..."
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
      Left            =   7200
      TabIndex        =   35
      Top             =   5040
      Width           =   1700
   End
   Begin VB.CommandButton cmdNoPhoto
      Caption         =   "No photo"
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
      Left            =   7200
      TabIndex        =   36
      Top             =   5490
      Width           =   1700
   End
   Begin VB.Label lblPhoto
      Caption         =   "JPEG, PNG, GIF or BMP. A large one is made smaller."
      BeginProperty Font
         Name            =   "Segoe UI"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   480
      Left            =   7200
      TabIndex        =   37
      Top             =   6000
      UseMnemonic     =   0   'False
      Width           =   3400
      ForeColor       =   &H00808080&
      WordWrap        =   -1  'True
   End
   Begin VB.CommandButton cmdOk
      Caption         =   "Save"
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
      Left            =   7860
      TabIndex        =   38
      Top             =   6930
      Width           =   1300
      Default         =   -1  'True
   End
   Begin VB.CommandButton cmdCancel
      Caption         =   "Cancel"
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
      Left            =   9300
      TabIndex        =   39
      Top             =   6930
      Width           =   1300
      Cancel          =   -1  'True
   End
End
Attribute VB_Name = "frmContact"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' Edits a contact. Only what the user changes is changed in the card.

Private card As ContactCard
Private rows As Collection      ' of ContactField
Private kinds As Collection     ' "TEL", "EMAIL", ...: one for each of them
Private follows As Boolean      ' "Shown as" follows the names
Private filling As Boolean
Private done As Boolean
Private photoChanged As Boolean
Private photoBytes() As Byte
Private photoSize As Long
Private photoKind As String

Public Function Edit(ByVal one As ContactCard, ByVal title As String) As Boolean
    Dim name As Variant, field As ContactField
    Set card = one
    done = False
    photoChanged = False
    filling = True
    Caption = title
    txtFirst.Text = card.NamePart(1)
    txtMiddle.Text = card.NamePart(2)
    txtLast.Text = card.NamePart(0)
    txtBefore.Text = card.NamePart(3)
    txtAfter.Text = card.NamePart(4)
    txtShown.Text = card.DisplayName
    chkCompany.Value = IIf(card.Kind = "org", 1, 0)
    txtOrganization.Text = card.Organization
    txtDepartment.Text = card.Department
    txtJob.Text = card.Text("TITLE")
    txtNickname.Text = card.TextList("NICKNAME")
    txtBirthday.Text = card.DateOf("BDAY")
    txtAnniversary.Text = card.DateOf(AnniversaryName())
    txtCategories.Text = card.TextList("CATEGORIES")
    txtNote.Text = card.Text("NOTE")
    imgPhoto.Visible = ShowPhoto(card, imgPhoto)
    cmdNoPhoto.Enabled = Not card.Component.First("PHOTO") Is Nothing
    Set rows = New Collection
    Set kinds = New Collection
    For Each name In FieldNames()
        For Each field In card.Fields(name)
            rows.Add field
            kinds.Add CStr(name)
        Next
    Next
    ShowRows 0
    follows = txtShown.Text = Composed()
    filling = False
    Show vbModal, frmMain
    Edit = done
    Unload Me
End Function

Private Function AnniversaryName() As String
    AnniversaryName = IIf(card.Version = "4.0", "ANNIVERSARY", "X-ANNIVERSARY")
End Function

Private Function Composed() As String
    Dim part As Variant
    For Each part In Array(txtBefore.Text, txtFirst.Text, txtMiddle.Text, txtLast.Text, txtAfter.Text)
        Composed = Trim$(Composed & " " & Trim$(part))
    Next
    If chkCompany.Value = 1 Or Composed = "" Then If Trim$(txtOrganization.Text) <> "" Then Composed = Trim$(txtOrganization.Text)
End Function

Private Sub Compose()
    If filling Or Not follows Then Exit Sub
    filling = True
    txtShown.Text = Composed()
    filling = False
End Sub

Private Sub txtFirst_Change()
    Compose
End Sub

Private Sub txtMiddle_Change()
    Compose
End Sub

Private Sub txtLast_Change()
    Compose
End Sub

Private Sub txtBefore_Change()
    Compose
End Sub

Private Sub txtAfter_Change()
    Compose
End Sub

Private Sub txtOrganization_Change()
    Compose
End Sub

Private Sub chkCompany_Click()
    Compose
End Sub

Private Sub txtShown_Change()
    If Not filling Then follows = txtShown.Text = Composed()
End Sub

Private Sub ShowRows(ByVal selected As Long)
    Dim i As Long
    lstFields.Clear
    For i = 1 To rows.Count
        lstFields.AddItem FieldLine(kinds(i), rows(i), ", ")
    Next
    If selected >= rows.Count Then selected = rows.Count - 1
    lstFields.ListIndex = selected
    cmdEditField.Enabled = rows.Count > 0
    cmdRemoveField.Enabled = rows.Count > 0
End Sub

Private Sub cmdAddField_Click()
    Dim field As New ContactField, kind As String
    kind = "TEL"
    If rows.Count > 0 And lstFields.ListIndex >= 0 Then kind = kinds(lstFields.ListIndex + 1)
    If Not frmField.Edit(field, kind, True, Me) Then Exit Sub
    rows.Add field
    kinds.Add kind
    ShowRows rows.Count - 1
End Sub

Private Sub cmdEditField_Click()
    Dim at As Long, kind As String
    at = lstFields.ListIndex
    If at < 0 Then Exit Sub
    kind = kinds(at + 1)
    If frmField.Edit(rows(at + 1), kind, False, Me) Then ShowRows at
End Sub

Private Sub lstFields_DblClick()
    cmdEditField_Click
End Sub

Private Sub cmdRemoveField_Click()
    Dim at As Long
    at = lstFields.ListIndex
    If at < 0 Then Exit Sub
    rows.Remove at + 1
    kinds.Remove at + 1
    ShowRows at
End Sub

Private Sub cmdPhoto_Click()
    Dim name As String, smaller As String
    name = PickFile(frmMain.dlgFile, False, "Photo", "Pictures (*.jpg;*.jpeg;*.png;*.gif;*.bmp)|*.jpg;*.jpeg;*.png;*.gif;*.bmp")
    If name = "" Then Exit Sub
    If Not ReadFileBytes(name, photoBytes, photoSize) Then MsgBox "The file cannot be read.", vbExclamation: Exit Sub
    If photoSize > 300000 Then
        ' (Many servers refuse large contacts.)
        smaller = PathJoin(Environ$("TEMP"), "wfc-contacts-" & NewUuid() & ".jpeg")
        If ConvertPicture(name, smaller, "jpeg", 800) Then ReadFileBytes smaller, photoBytes, photoSize
        RemoveFile smaller
        If photoSize > 500000 Then MsgBox "This picture is too large and cannot be made smaller here. Up to 500 KB is possible.", vbExclamation: Exit Sub
    End If
    photoKind = PictureKind(photoBytes, photoSize)
    If photoKind = "" Then MsgBox "This is no JPEG, PNG, GIF or BMP picture.", vbExclamation: Exit Sub
    If Not ShowPicture(photoBytes, photoSize, photoKind, imgPhoto) Then MsgBox "This picture cannot be shown, it may be damaged.", vbExclamation: Exit Sub
    imgPhoto.Visible = True
    photoChanged = True
    cmdNoPhoto.Enabled = True
End Sub

Private Sub cmdNoPhoto_Click()
    photoSize = 0
    photoChanged = True
    imgPhoto.Visible = False
    cmdNoPhoto.Enabled = False
End Sub

Private Sub cmdOk_Click()
    Dim name As Variant, all As Collection, i As Long
    If Trim$(txtShown.Text) = "" Then txtShown.Text = Composed()
    If Trim$(txtShown.Text) = "" And rows.Count = 0 Then
        MsgBox "Give the contact a name first.", vbExclamation
        txtFirst.SetFocus
        Exit Sub
    End If
    card.NamePart(1) = Trim$(txtFirst.Text)
    card.NamePart(2) = Trim$(txtMiddle.Text)
    card.NamePart(0) = Trim$(txtLast.Text)
    card.NamePart(3) = Trim$(txtBefore.Text)
    card.NamePart(4) = Trim$(txtAfter.Text)
    If chkCompany.Value = 1 Then card.Kind = "org" Else If card.Kind = "org" Then card.Kind = "individual"
    card.Organization = Trim$(txtOrganization.Text)
    card.Department = Trim$(txtDepartment.Text)
    card.Text("TITLE") = txtJob.Text
    card.TextList("NICKNAME") = txtNickname.Text
    card.DateOf("BDAY") = txtBirthday.Text
    card.DateOf(AnniversaryName()) = txtAnniversary.Text
    card.TextList("CATEGORIES") = txtCategories.Text
    card.Text("NOTE") = txtNote.Text
    For Each name In FieldNames()
        Set all = New Collection
        For i = 1 To rows.Count
            If kinds(i) = name Then all.Add rows(i)
        Next
        card.SetFields name, all
    Next
    If photoChanged Then card.SetPhoto photoBytes, photoSize, photoKind
    If Trim$(txtShown.Text) <> "" Then card.DisplayName = Trim$(txtShown.Text)
    done = True
    Hide
End Sub

Private Sub cmdCancel_Click()
    Hide
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    If UnloadMode = vbFormControlMenu Then Cancel = True: Hide
End Sub
