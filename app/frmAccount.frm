VERSION 5.00
Begin VB.Form frmAccount
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Add account"
   ClientHeight    =   3900
   ClientWidth     =   7200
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
   ScaleWidth      =   7200
   StartUpPosition =   1
   Begin VB.Label lblAddress
      Caption         =   "&Address"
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
      Width           =   1500
   End
   Begin VB.TextBox txtAddress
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
      Left            =   1800
      TabIndex        =   1
      Top             =   150
      Width           =   5250
   End
   Begin VB.Label lblHint
      Caption         =   "E-mail address, domain, or the address of the server (https://...)"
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
      Left            =   1800
      TabIndex        =   2
      Top             =   540
      UseMnemonic     =   0   'False
      Width           =   5250
      ForeColor       =   &H00808080&
   End
   Begin VB.Label lblUser
      Caption         =   "&User name"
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
      TabIndex        =   3
      Top             =   975
      UseMnemonic     =   -1  'True
      Width           =   1500
   End
   Begin VB.TextBox txtUser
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
      Left            =   1800
      TabIndex        =   4
      Top             =   930
      Width           =   5250
   End
   Begin VB.Label lblHint2
      Caption         =   "Empty: the e-mail address"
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
      Left            =   1800
      TabIndex        =   5
      Top             =   1320
      UseMnemonic     =   0   'False
      Width           =   5250
      ForeColor       =   &H00808080&
   End
   Begin VB.Label lblPassword
      Caption         =   "&Password"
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
      Top             =   1755
      UseMnemonic     =   -1  'True
      Width           =   1500
   End
   Begin VB.TextBox txtPassword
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
      Left            =   1800
      TabIndex        =   7
      Top             =   1710
      Width           =   5250
      PasswordChar    =   "*"
   End
   Begin VB.Label lblHint3
      Caption         =   "Some services want an app password here."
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
      Left            =   1800
      TabIndex        =   8
      Top             =   2100
      UseMnemonic     =   0   'False
      Width           =   5250
      ForeColor       =   &H00808080&
   End
   Begin VB.Label lblProblem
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
      Height          =   720
      Left            =   150
      TabIndex        =   9
      Top             =   2490
      UseMnemonic     =   0   'False
      Width           =   6900
      WordWrap        =   -1  'True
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
      Left            =   4260
      TabIndex        =   10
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
      Left            =   5700
      TabIndex        =   11
      Top             =   3330
      Width           =   1300
      Cancel          =   -1  'True
   End
   Begin VB.Timer tmrWork
      Left            =   0
      Top             =   0
      Enabled         =   0   'False
      Interval        =   150
   End
End
Attribute VB_Name = "frmAccount"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' Adds an account, or takes a new password for one.

Private library As ContactLibrary
Private account As ContactAccount   ' Nothing for a new one
Private working As Boolean
Private done As Boolean

Public Function AddTo(ByVal one As ContactLibrary) As Boolean
    Set library = one
    Set account = Nothing
    done = False
    Show vbModal, frmMain
    AddTo = done
    Unload Me
End Function

Public Function ChangePassword(ByVal one As ContactLibrary, ByVal changed As ContactAccount) As Boolean
    Set library = one
    Set account = changed
    done = False
    Caption = "New password"
    txtAddress.Text = account.Name
    txtUser.Text = account.UserName
    txtAddress.Enabled = False
    txtUser.Enabled = False
    Show vbModal, frmMain
    ChangePassword = done
    Unload Me
End Function

Private Sub Form_Activate()
    If Not account Is Nothing Then txtPassword.SetFocus
End Sub

Private Sub cmdOk_Click()
    Dim hosts As String
    If txtPassword.Text = "" Or Trim$(txtAddress.Text) = "" Then lblProblem.Caption = "The address and the password are needed.": Exit Sub
    If Not account Is Nothing Then
        done = library.SetAccountPassword(account, txtPassword.Text)
        If done Then Hide Else lblProblem.Caption = "The password cannot be saved."
        Exit Sub
    End If
    SetWorking True
    library.Lively = True
    Do
        Set account = library.AddAccount(txtAddress.Text, txtUser.Text, txtPassword.Text, hosts)
        If Not account Is Nothing Or library.AskForHost = "" Then Exit Do
        If MsgBox("The contacts of " & Trim$(txtAddress.Text) & " are on another server:" & vbCrLf & vbCrLf & library.AskForHost & vbCrLf & vbCrLf & _
            "Send your user name and password there? Say yes only when this name belongs to your provider.", vbYesNo + vbQuestion + vbDefaultButton2) <> vbYes Then Exit Do
        hosts = Trim$(hosts & " " & library.AskForHost)
    Loop
    SetWorking False
    If account Is Nothing Then lblProblem.Caption = library.Problem: Exit Sub
    done = True
    Hide
End Sub

Private Sub SetWorking(ByVal value As Boolean)
    working = value
    cmdOk.Enabled = Not value
    txtAddress.Enabled = Not value
    txtUser.Enabled = Not value
    txtPassword.Enabled = Not value
    tmrWork.Enabled = value
End Sub

Private Sub tmrWork_Timer()
    If working Then lblProblem.Caption = ProgressText
End Sub

Private Sub cmdCancel_Click()
    If working Then library.Cancel Else Hide
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    If UnloadMode = vbFormControlMenu Then Cancel = True: cmdCancel_Click
End Sub
