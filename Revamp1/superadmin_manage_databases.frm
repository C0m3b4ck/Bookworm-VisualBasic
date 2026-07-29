VERSION 5.00
Begin VB.Form superadmin_manage_databases 
   BackColor       =   &H8000000D&
   Caption         =   "Manage Databases (Superadmin)"
   ClientHeight    =   2625
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   ScaleHeight     =   2625
   ScaleWidth      =   4680
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdSubmit 
      Caption         =   "Execute"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   2400
      TabIndex        =   4
      Top             =   1800
      Width           =   2175
   End
   Begin VB.ComboBox cboChoice 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   120
      TabIndex        =   3
      Text            =   "Please select choice to execute..."
      Top             =   1320
      Width           =   4335
   End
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
      Height          =   735
      Left            =   120
      TabIndex        =   1
      Top             =   1800
      Width           =   2175
   End
   Begin VB.Label Label2 
      BackColor       =   &H8000000D&
      Caption         =   "Select action:"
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
      Left            =   1080
      TabIndex        =   2
      Top             =   720
      Width           =   2535
   End
   Begin VB.Label Label1 
      BackColor       =   &H8000000D&
      Caption         =   "Manage Databases"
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
      Top             =   120
      Width           =   4575
   End
End
Attribute VB_Name = "superadmin_manage_databases"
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

Private Sub cmdSubmit_Click()
If (cboChoice.Text = "Create") Then
    superadmin_createdb.Init
ElseIf (cboChoice.Text = "Modify") Then
    MsgBox "Currently unfinished!", vbExclamation
ElseIf (cboChoice.Text = "Delete") Then
    superadmin_deletedb.Init
Else
    MsgBox "Please select a choice!", vbExclamation
End If
End Sub

Private Sub Form_Load()
' populate combo box
cboChoice.AddItem "Create"
cboChoice.AddItem "Modify"
cboChoice.AddItem "Delete"
End Sub
