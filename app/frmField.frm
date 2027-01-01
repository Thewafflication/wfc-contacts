VERSION 5.00
Begin VB.Form frmField
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Phone, mail, address"
   ClientHeight    =   3900
   ClientWidth     =   6300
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
   ScaleHeight     =   3900
   ScaleWidth      =   6300
   StartUpPosition =   1
   Begin VB.Label lblKind
      Caption         =   "&What"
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
      Width           =   1200
   End
   Begin VB.ComboBox cboKind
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
      Width           =   4650
      Style           =   2  'Dropdown List
   End
   Begin VB.Label lblLabel
      Caption         =   "&Label"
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
      Top             =   645
      UseMnemonic     =   -1  'True
      Width           =   1200
   End
   Begin VB.ComboBox cboLabel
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
      Top             =   600
      Width           =   4650
   End
   Begin VB.Label lblValue
      Caption         =   "&Number"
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
      Top             =   1095
      UseMnemonic     =   -1  'True
      Width           =   1300
   End
   Begin VB.TextBox txtValue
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
      Top             =   1050
      Width           =   4650
   End
   Begin VB.Label lblPart
      Caption         =   "Street"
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
      Index           =   0
      Left            =   150
      TabIndex        =   6
      Top             =   1095
      UseMnemonic     =   0   'False
      Width           =   1300
   End
   Begin VB.TextBox txtPart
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
      Index           =   0
      Left            =   1500
      TabIndex        =   7
      Top             =   1050
      Width           =   4650
   End
   Begin VB.Label lblPart
      Caption         =   "Postcode"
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
      Index           =   1
      Left            =   150
      TabIndex        =   8
      Top             =   1515
      UseMnemonic     =   0   'False
      Width           =   1300
   End
   Begin VB.TextBox txtPart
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
      Index           =   1
      Left            =   1500
      TabIndex        =   9
      Top             =   1470
      Width           =   4650
   End
   Begin VB.Label lblPart
      Caption         =   "City"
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
      Index           =   2
      Left            =   150
      TabIndex        =   10
      Top             =   1935
      UseMnemonic     =   0   'False
      Width           =   1300
   End
   Begin VB.TextBox txtPart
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
      Index           =   2
      Left            =   1500
      TabIndex        =   11
      Top             =   1890
      Width           =   4650
   End
   Begin VB.Label lblPart
      Caption         =   "Region"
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
      Index           =   3
      Left            =   150
      TabIndex        =   12
      Top             =   2355
      UseMnemonic     =   0   'False
      Width           =   1300
   End
   Begin VB.TextBox txtPart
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
      Index           =   3
      Left            =   1500
      TabIndex        =   13
      Top             =   2310
      Width           =   4650
   End
   Begin VB.Label lblPart
      Caption         =   "Country"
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
      Index           =   4
      Left            =   150
      TabIndex        =   14
      Top             =   2775
      UseMnemonic     =   0   'False
      Width           =   1300
   End
   Begin VB.TextBox txtPart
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
      Index           =   4
      Left            =   1500
      TabIndex        =   15
      Top             =   2730
      Width           =   4650
   End
   Begin VB.CommandButton cmdOk
      Caption         =   "OK"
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
      Left            =   3360
      TabIndex        =   16
      Top             =   3330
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
      Left            =   4800
      TabIndex        =   17
      Top             =   3330
      Width           =   1300
      Cancel          =   -1  'True
   End
End
Attribute VB_Name = "frmField"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' One phone number, mail address, postal address or web page.

Private done As Boolean

Public Function Edit(ByVal field As ContactField, kind As String, ByVal isNew As Boolean, ByVal owner As Form) As Boolean
    Dim name As Variant, i As Long
    done = False
    For Each name In FieldNames()
        cboKind.AddItem FieldTitle(name)
        If name = kind Then cboKind.ListIndex = cboKind.ListCount - 1
    Next
    cboKind.Enabled = isNew
    cboLabel.Text = field.Label
    txtValue.Text = IIf(kind = "ADR", "", field.Text)
    If kind = "ADR" Then
        For i = 0 To 4
            txtPart(i).Text = field.Part(PartNumber(i))
        Next
    End If
    Show vbModal, owner
    If done Then
        kind = FieldNames()(cboKind.ListIndex)
        field.Label = Trim$(cboLabel.Text)
        If kind = "ADR" Then
            For i = 0 To 4
                field.Part(PartNumber(i)) = Trim$(txtPart(i).Text)
            Next
        Else
            field.Text = Trim$(txtValue.Text)
        End If
    End If
    Edit = done
    Unload Me
End Function

Private Function PartNumber(ByVal index As Long) As Long
    PartNumber = Choose(index + 1, 2, 5, 3, 4, 6)
End Function

Private Sub cboKind_Click()
    Dim kind As String, i As Long, one As Variant, before As String
    kind = FieldNames()(cboKind.ListIndex)
    txtValue.Visible = kind <> "ADR"
    lblValue.Visible = kind <> "ADR"
    lblValue.Caption = IIf(kind = "TEL", "&Number", "&Address")
    For i = 0 To 4
        txtPart(i).Visible = kind = "ADR"
        lblPart(i).Visible = kind = "ADR"
    Next
    before = cboLabel.Text
    cboLabel.Clear
    For Each one In Split(IIf(kind = "TEL", "mobile,home,work,work mobile,fax,home fax,work fax,pager", "home,work"), ",")
        cboLabel.AddItem one
    Next
    cboLabel.Text = before
End Sub

Private Sub cmdOk_Click()
    Dim text As String, i As Long
    If txtValue.Visible Then
        text = Trim$(txtValue.Text)
    Else
        For i = 0 To 4
            text = text & Trim$(txtPart(i).Text)
        Next
    End If
    If text = "" Then MsgBox "There is nothing in it yet.", vbExclamation: Exit Sub
    done = True
    Hide
End Sub

Private Sub cmdCancel_Click()
    Hide
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    If UnloadMode = vbFormControlMenu Then Cancel = True: Hide
End Sub
