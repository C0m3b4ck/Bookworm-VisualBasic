VERSION 5.00
Begin VB.Form user_menu 
   BackColor       =   &H8000000D&
   Caption         =   "Main Menu - User"
   ClientHeight    =   4860
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   ScaleHeight     =   4860
   ScaleWidth      =   4680
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdLogout 
      Caption         =   "Log Out"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   240
      TabIndex        =   4
      Top             =   2760
      Width           =   4215
   End
   Begin VB.CommandButton cmdHelp 
      Caption         =   "Help"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   240
      TabIndex        =   3
      Top             =   1680
      Width           =   4215
   End
   Begin VB.CommandButton cmdLoans 
      Caption         =   "Manage Loans"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   240
      TabIndex        =   2
      Top             =   600
      Width           =   4215
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "Exit"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   240
      TabIndex        =   1
      Top             =   3840
      Width           =   4215
   End
   Begin VB.Label Label1 
      BackColor       =   &H8000000D&
      Caption         =   "User Menu"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   24
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   1080
      TabIndex        =   0
      Top             =   0
      Width           =   2535
   End
End
Attribute VB_Name = "user_menu"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdExit_Click()
Dim answer As Integer
answer = MsgBox("Are you sure you want to exit Bookworm?", vbQuestion + vbYesNo, "Sure you want to exit Bookworm?")
If answer = vbYes Then
    MsgBox "Bye from Bookworm!", vbOKOnly, "Bye from Bookworm!"
    
    MakeWorklog (1)
    
    'unload all forms
    UnloadAllForms (1)
    
    'unload me as last
    Unload Me
    
    End
Else
    MsgBox "Returning to menu...", vbOKOnly, "Returning to menu..."
    
End If
End Sub

Private Sub cmdHelp_Click()
MsgBox "Help coming soon!", vbOKOnly, "COMING SOON!"
End Sub

Private Sub cmdLoans_Click()
superadmin_manage_loans.Init
End Sub

Private Sub cmdLogout_Click()

UnloadAllForms (1)
userStatus = 0
mainmenu.Init

MakeWorklog (1)

'unload as last form action
Unload Me
End Sub

Public Sub Init()
Me.Show
End Sub

