VERSION 5.00
Begin VB.Form helpmenu_main 
   BackColor       =   &H8000000D&
   Caption         =   "Main Menu Help"
   ClientHeight    =   5595
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   3885
   LinkTopic       =   "Form10"
   ScaleHeight     =   5595
   ScaleWidth      =   3885
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdBack 
      Caption         =   "Back"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   0
      TabIndex        =   5
      Top             =   4680
      Width           =   3855
   End
   Begin VB.CommandButton cmdAbout 
      Caption         =   "About the Program"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   0
      TabIndex        =   4
      Top             =   3720
      Width           =   3855
   End
   Begin VB.CommandButton cmdHelp 
      Caption         =   "Help"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   0
      TabIndex        =   3
      Top             =   2760
      Width           =   3855
   End
   Begin VB.CommandButton cmdRegister 
      Caption         =   "Register"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   0
      TabIndex        =   2
      Top             =   1800
      Width           =   3855
   End
   Begin VB.CommandButton cmdLogin 
      Caption         =   "Login"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   0
      TabIndex        =   1
      Top             =   840
      Width           =   3855
   End
   Begin VB.Label Label1 
      BackColor       =   &H8000000D&
      Caption         =   "Help Menu"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   24
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   720
      TabIndex        =   0
      Top             =   120
      Width           =   2535
   End
End
Attribute VB_Name = "helpmenu_main"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()

End Sub

Private Sub cmdAbout_Click()
MsgBox "Bookworm is a library management program." & vbNewLine & "Made by C0m3b4ck under APL 2.0 License, with some code used from Kaustubh Navnath Kulkarni." & vbNewLine & "Language used is Visual Basic 6.0", MsgOkOnly, "About the program"
End Sub

Private Sub cmdBack_Click()
Me.Hide
End Sub

Private Sub cmdHelp_Click()
MsgBox "This is the Help Menu, showing you useful information about the program's options!", MsgOkOnly, "Help - Help"
End Sub

Private Sub cmdLogin_Click()
MsgBox "This is the option where you provide your credentials in order for account access once the account is created!", MsgOkOnly, "Login - Help"
End Sub

Private Sub cmdRegister_Click()
MsgBox "Register option is used to create new accounts." & vbNewLine & "Provide username, password and user status while creating new account." & vbNewLine & "Once you register an account, log in with the username and password.", MsgOkOnly, "Help - Register"
End Sub

Public Sub Init()
Me.Show
End Sub

