VERSION 5.00
Begin VB.Form frmConflict
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Two versions of a contact"
   ClientHeight    =   6600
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
   ScaleHeight     =   6600
   ScaleWidth      =   10800
   StartUpPosition =   1
   Begin VB.Label lblText
      Caption         =   "This contact was changed here and on the server, and the changes do not fit together. Nothing is lost whatever you choose: the other version goes to the folder ""removed""."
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
      Left            =   150
      TabIndex        =   0
      Top             =   150
      UseMnemonic     =   0   'False
      Width           =   10500
      WordWrap        =   -1  'True
   End
   Begin VB.Label lblMine
      Caption         =   "Changed here"
      BeginProperty Font
         Name            =   "Segoe UI"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   150
      TabIndex        =   1
      Top             =   780
      UseMnemonic     =   0   'False
      Width           =   5100
   End
   Begin VB.Label lblTheirs
      Caption         =   "From the server"
      BeginProperty Font
         Name            =   "Segoe UI"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   5550
      TabIndex        =   2
      Top             =   780
      UseMnemonic     =   0   'False
      Width           =   5100
   End
   Begin VB.TextBox txtMine
      BeginProperty Font
         Name            =   "Segoe UI"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4800
      Left            =   150
      TabIndex        =   3
      Top             =   1080
      Width           =   5100
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
   End
   Begin VB.TextBox txtTheirs
      BeginProperty Font
         Name            =   "Segoe UI"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4800
      Left            =   5550
      TabIndex        =   4
      Top             =   1080
      Width           =   5100
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
   End
   Begin VB.CommandButton cmdMine
      Caption         =   "Keep &mine"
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
      Left            =   150
      TabIndex        =   5
      Top             =   6030
      Width           =   2000
   End
   Begin VB.CommandButton cmdTheirs
      Caption         =   "Keep the &server's"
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
      Left            =   5550
      TabIndex        =   6
      Top             =   6030
      Width           =   2000
   End
   Begin VB.CommandButton cmdBoth
      Caption         =   "Keep &both as two contacts"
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
      Left            =   2300
      TabIndex        =   7
      Top             =   6030
      Width           =   2600
   End
   Begin VB.CommandButton cmdCancel
      Caption         =   "Later"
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
      Left            =   9350
      TabIndex        =   8
      Top             =   6030
      Width           =   1300
      Cancel          =   -1  'True
   End
End
Attribute VB_Name = "frmConflict"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' Shows both versions of a contact and lets the user choose.

Private choice As String

' "mine", "theirs", "both", or "" for later.
Public Function Ask(ByVal theirs As ContactCard, ByVal mine As ContactCard) As String
    choice = ""
    txtMine.Text = Whole(mine)
    txtTheirs.Text = Whole(theirs)
    Show vbModal, frmMain
    Ask = choice
    Unload Me
End Function

Private Function Whole(ByVal card As ContactCard) As String
    If card Is Nothing Then Whole = "(cannot be read)": Exit Function
    Whole = card.DisplayName & vbCrLf & PlaceOfWork(card) & vbCrLf & vbCrLf & DetailsOf(card) & _
        IIf(card.Component.First("PHOTO") Is Nothing, "", vbCrLf & "With a photo")
End Function

Private Sub cmdMine_Click()
    choice = "mine"
    Hide
End Sub

Private Sub cmdTheirs_Click()
    choice = "theirs"
    Hide
End Sub

Private Sub cmdBoth_Click()
    choice = "both"
    Hide
End Sub

Private Sub cmdCancel_Click()
    Hide
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    If UnloadMode = vbFormControlMenu Then Cancel = True: Hide
End Sub
