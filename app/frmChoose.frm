VERSION 5.00
Begin VB.Form frmChoose
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Contacts"
   ClientHeight    =   3900
   ClientWidth     =   5400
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
   ScaleWidth      =   5400
   StartUpPosition =   1
   Begin VB.Label lblQuestion
      Caption         =   ""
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
      Width           =   5100
      WordWrap        =   -1  'True
   End
   Begin VB.ListBox lstChoice
      BeginProperty Font
         Name            =   "Segoe UI"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2490
      Left            =   150
      TabIndex        =   1
      Top             =   660
      Width           =   5100
      IntegralHeight  =   0   'False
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
      Left            =   2460
      TabIndex        =   2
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
      Left            =   3900
      TabIndex        =   3
      Top             =   3330
      Width           =   1300
      Cancel          =   -1  'True
   End
End
Attribute VB_Name = "frmChoose"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' Lets the user choose one of some texts.

Private chosen As Long

' The number of the text from 1, or 0.
Public Function Ask(ByVal question As String, ByVal texts As Collection) As Long
    Dim one As Variant
    chosen = 0
    lblQuestion.Caption = question
    For Each one In texts
        lstChoice.AddItem one
    Next
    lstChoice.ListIndex = 0
    Show vbModal, frmMain
    Ask = chosen
    Unload Me
End Function

Private Sub lstChoice_DblClick()
    cmdOk_Click
End Sub

Private Sub cmdOk_Click()
    chosen = lstChoice.ListIndex + 1
    Hide
End Sub

Private Sub cmdCancel_Click()
    Hide
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    If UnloadMode = vbFormControlMenu Then Cancel = True: Hide
End Sub
