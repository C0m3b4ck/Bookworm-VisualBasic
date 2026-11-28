VERSION 5.00
Begin VB.Form superadmin_database_help 
   BackColor       =   &H8000000D&
   Caption         =   "Help - Superadmin Database"
   ClientHeight    =   4800
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   ScaleHeight     =   4800
   ScaleWidth      =   4680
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
      Left            =   240
      TabIndex        =   4
      Top             =   3840
      Width           =   4215
   End
   Begin VB.CommandButton cmdRemove 
      Caption         =   "Database Removal"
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
      Left            =   240
      TabIndex        =   3
      Top             =   2760
      Width           =   4215
   End
   Begin VB.CommandButton cmdModify 
      Caption         =   "Database Modification"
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
      Left            =   240
      TabIndex        =   2
      Top             =   1680
      Width           =   4215
   End
   Begin VB.CommandButton cmdCreate 
      Caption         =   "Database Creation"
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
      Left            =   240
      TabIndex        =   1
      Top             =   600
      Width           =   4215
   End
   Begin VB.Label Label1 
      BackColor       =   &H8000000D&
      Caption         =   "Help"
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
      Left            =   1680
      TabIndex        =   0
      Top             =   0
      Width           =   1215
   End
End
Attribute VB_Name = "superadmin_database_help"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdBack_Click()
Me.Hide
End Sub

Private Sub cmdRemove_Click()
MsgBox "Select a database from the list, then press Delete to remove the database.", vbOKOnly, "Help - Database Removal"
End Sub

Private Sub cmdModify_Click()
MsgBox "Select a database, modify the parameters in text fields, then press Modify. If no error appears, the fields have been changed succesfully.", vbOKOnly, "Help - Database Modification"
End Sub

Private Sub cmdCreate_Click()
MsgBox "Fill out the text forms, then click Create. If no error appears, the database has been created.", vbOKOnly, "Help - Database Creation"
End Sub

Public Sub Init()
Me.Show
End Sub

