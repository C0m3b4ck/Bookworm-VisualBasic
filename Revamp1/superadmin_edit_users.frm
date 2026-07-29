VERSION 5.00
Begin VB.Form superadmin_edit_users 
   BackColor       =   &H8000000D&
   Caption         =   "Edit Users"
   ClientHeight    =   3765
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   ScaleHeight     =   3765
   ScaleWidth      =   4680
   StartUpPosition =   3  'Windows Default
   Begin VB.ComboBox cboDB 
      Height          =   315
      Left            =   1440
      TabIndex        =   12
      Top             =   480
      Width           =   3135
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "Edit"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   1560
      TabIndex        =   11
      Top             =   3120
      Width           =   1575
   End
   Begin VB.TextBox txtSearch 
      Height          =   495
      Left            =   1440
      TabIndex        =   9
      Top             =   2160
      Width           =   3135
   End
   Begin VB.CommandButton cmdClear 
      Caption         =   "Clear"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   0
      TabIndex        =   8
      Top             =   3120
      Width           =   1335
   End
   Begin VB.TextBox txtRole 
      Height          =   525
      Left            =   1200
      TabIndex        =   5
      Top             =   1560
      Width           =   3375
   End
   Begin VB.TextBox txtID 
      Height          =   525
      Left            =   1200
      TabIndex        =   4
      Top             =   960
      Width           =   3375
   End
   Begin VB.CommandButton cmdBack 
      Caption         =   "Back"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   3240
      TabIndex        =   2
      Top             =   3120
      Width           =   1335
   End
   Begin VB.ComboBox cboUsers 
      Height          =   315
      Left            =   2040
      TabIndex        =   0
      Text            =   "User List"
      Top             =   2760
      Width           =   2535
   End
   Begin VB.Label Label6 
      BackColor       =   &H8000000D&
      Caption         =   "Database:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   0
      TabIndex        =   13
      Top             =   480
      Width           =   1335
   End
   Begin VB.Label Label5 
      BackColor       =   &H8000000D&
      Caption         =   "Search:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   0
      TabIndex        =   10
      Top             =   2160
      Width           =   1335
   End
   Begin VB.Label Label4 
      BackColor       =   &H8000000D&
      Caption         =   "Role:"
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
      Left            =   0
      TabIndex        =   7
      Top             =   1560
      Width           =   1215
   End
   Begin VB.Label Label3 
      BackColor       =   &H8000000D&
      Caption         =   "ID:"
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
      Left            =   480
      TabIndex        =   6
      Top             =   960
      Width           =   615
   End
   Begin VB.Label Label2 
      BackColor       =   &H8000000D&
      Caption         =   "Select user to edit:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   0
      TabIndex        =   3
      Top             =   2760
      Width           =   2295
   End
   Begin VB.Label label1 
      BackColor       =   &H8000000D&
      Caption         =   "Edit Users"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   1320
      TabIndex        =   1
      Top             =   0
      Width           =   1935
   End
End
Attribute VB_Name = "superadmin_edit_users"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private csvFiles() As String
Private currentFile As String
Private categoriesFile As String ' Declare this if you have categoriesFile usage elsewhere

Private Sub cmdBack_Click()
    If userStatus = 2 Then
        admin_menu.Show
        Me.Hide
    ElseIf userStatus = 3 Then
        superadmin_menu.Show
        Me.Hide
End If
End Sub

Private Sub cmdClear_Click()
    txtID.Text = ""
    txtRole.Text = ""
    txtSearch.Text = ""
End Sub

Public Sub Init()
    Me.Show
End Sub
