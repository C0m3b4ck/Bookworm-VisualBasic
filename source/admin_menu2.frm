VERSION 5.00
Begin VB.Form admin_menu 
   BackColor       =   &H8000000D&
   Caption         =   "Admin Menu"
   ClientHeight    =   7830
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   3075
   LinkTopic       =   "Admin Menu"
   ScaleHeight     =   7830
   ScaleWidth      =   3075
   StartUpPosition =   3  'Windows Default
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
      Height          =   855
      Left            =   0
      TabIndex        =   7
      Top             =   4800
      Width           =   3015
   End
   Begin VB.CommandButton cmdAdminpanel 
      Caption         =   "Admin Panel"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   0
      TabIndex        =   6
      Top             =   3840
      Width           =   3015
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
      Left            =   0
      TabIndex        =   5
      Top             =   6840
      Width           =   3015
   End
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
      Left            =   0
      TabIndex        =   4
      Top             =   5760
      Width           =   3015
   End
   Begin VB.CommandButton cmdManageloans 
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
      Left            =   0
      TabIndex        =   3
      Top             =   2760
      Width           =   3015
   End
   Begin VB.CommandButton cmdManagereaders 
      Caption         =   "Manage Readers"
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
      Left            =   0
      TabIndex        =   2
      Top             =   1680
      Width           =   3015
   End
   Begin VB.CommandButton cmdManagebooks 
      Caption         =   "Manage Books"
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
      Left            =   0
      TabIndex        =   1
      Top             =   600
      Width           =   3015
   End
   Begin VB.Label Label1 
      BackColor       =   &H8000000D&
      Caption         =   "Admin Menu"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   24
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   120
      TabIndex        =   0
      Top             =   0
      Width           =   3015
   End
End
Attribute VB_Name = "admin_menu"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdManagebooks_Click()
superadmin_manage_books.Init

End Sub

Private Sub cmdAdminpanel_Click()
admin_panel.Show
End Sub

Private Sub cmdExit_Click()
Dim answer As Integer
answer = MsgBox("Are you sure you want to exit Bookworm?", vbQuestion + vbYesNo, "Sure you want to exit Bookworm?")
If answer = vbYes Then
    MsgBox "Bye from Bookworm!", vbOKOnly, "Bye from Bookworm!"
    
    MakeWorklog (2)
    
    'unload all forms
    UnloadAllForms (2)
    
    'unload me as last
    Unload Me
    
    End
Else
    MsgBox "Returning to menu...", vbOKOnly, "Returning to menu..."
    
End If
End Sub

Private Sub cmdLogout_Click()

UnloadAllForms (2)
userStatus = 0
mainmenu.Init

MakeWorklog (2)

'unload as last
Unload Me
End Sub

Private Sub cmdManageloans_Click()
superadmin_manage_loans.Init
End Sub

Private Sub cmdManageReaders_Click()
superadmin_manage_readers.Init
End Sub

Public Sub Init()
Me.Show
End Sub

