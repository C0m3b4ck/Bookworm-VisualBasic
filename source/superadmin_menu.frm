VERSION 5.00
Begin VB.Form superadmin_menu 
   BackColor       =   &H8000000D&
   Caption         =   "Superadmin Menu"
   ClientHeight    =   8040
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5640
   LinkTopic       =   "Superadmin Menu"
   ScaleHeight     =   8040
   ScaleWidth      =   5640
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdSettings 
      Caption         =   "Settings"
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
      Top             =   4920
      Width           =   5535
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
      Height          =   975
      Left            =   0
      TabIndex        =   6
      Top             =   3840
      Width           =   5535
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
      Top             =   6960
      Width           =   5535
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
      Top             =   5880
      Width           =   5535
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
      Width           =   5535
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
      Width           =   5535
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
      Width           =   5535
   End
   Begin VB.Label Label1 
      BackColor       =   &H8000000D&
      Caption         =   "Superadmin Menu"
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
      Left            =   600
      TabIndex        =   0
      Top             =   0
      Width           =   4335
   End
End
Attribute VB_Name = "superadmin_menu"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdManagebooks_Click()
superadmin_manage_books.Init

End Sub

Private Sub cmdAdminpanel_Click()
superadmin_panel.Init
End Sub

Private Sub cmdExit_Click()
Dim answer As Integer
answer = MsgBox("Are you sure you want to exit Bookworm?", vbQuestion + vbYesNo, "Sure you want to exit Bookworm?")
If answer = vbYes Then
    MsgBox "Bye from Bookworm!", vbOKOnly, "Bye from Bookworm!"
    
    MakeWorklog (3)
        
    'unload all forms
    UnloadAllForms (3)
    
    'unload me as last
    Unload Me
    End
Else
    MsgBox "Returning to menu...", vbOKOnly, "Returning to menu..."
    
End If
End Sub

Private Sub cmdLogout_Click()
MakeWorklog (3)

UnloadAllForms (3)
userStatus = 0
mainmenu.Init

'unload as last form action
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

Private Sub cmdSettings_Click()
settings.Init
End Sub

Private Sub Form_Load()
    LoadAllForms (3)
End Sub
