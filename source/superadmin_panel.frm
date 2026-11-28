VERSION 5.00
Begin VB.Form superadmin_panel 
   BackColor       =   &H8000000D&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Superadmin Panel"
   ClientHeight    =   2070
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   4530
   LinkTopic       =   "Form10"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2070
   ScaleWidth      =   4530
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdExecute 
      Caption         =   "Execute"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   2400
      TabIndex        =   4
      Top             =   1320
      Width           =   2055
   End
   Begin VB.ComboBox cboChoice 
      Height          =   315
      Left            =   240
      TabIndex        =   3
      Top             =   960
      Width           =   4095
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
      Height          =   735
      Left            =   120
      TabIndex        =   1
      Top             =   1320
      Width           =   2175
   End
   Begin VB.Label Label2 
      BackColor       =   &H8000000D&
      Caption         =   "Select choice:"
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
      Left            =   960
      TabIndex        =   2
      Top             =   480
      Width           =   2535
   End
   Begin VB.Label Label1 
      BackColor       =   &H8000000D&
      Caption         =   "Superadmin Panel"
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
      Left            =   120
      TabIndex        =   0
      Top             =   0
      Width           =   4575
   End
End
Attribute VB_Name = "superadmin_panel"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdBack_Click()
superadmin_menu.Show
Me.Hide
End Sub

Public Sub Init()
Me.Show
End Sub

Private Sub cmdExecute_Click()
If (cboChoice.Text = "Manage Databases") Then
    superadmin_manage_databases.Init
ElseIf (cboChoice.Text = "Manage Users") Then
    MsgBox "Note: feature unfinished!", vbExclamation
    superadmin_manage_users.Init
ElseIf (cboChoice.Text = "Update Program") Then
    MsgBox "Currently unfinished!", vbExclamation
ElseIf (cboChoice.Text = "Make Backup") Then
    MsgBox "Currently unfinished!", vbExclamation
Else
    MsgBox "Please select a choice!", vbExclamation
End If
End Sub

Private Sub Form_Load()
' populate combo box
cboChoice.AddItem "Manage Databases"
cboChoice.AddItem "Manage Users"
cboChoice.AddItem "Update Program"
cboChoice.AddItem "Make Backup"
End Sub
