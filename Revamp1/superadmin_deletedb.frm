VERSION 5.00
Begin VB.Form superadmin_deletedb 
   BackColor       =   &H8000000D&
   Caption         =   "Delete Database"
   ClientHeight    =   3090
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   ScaleHeight     =   3090
   ScaleWidth      =   4680
   StartUpPosition =   3  'Windows Default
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
      Height          =   975
      Left            =   120
      TabIndex        =   3
      Top             =   1920
      Width           =   2055
   End
   Begin VB.CommandButton cmdBrowse 
      Caption         =   "Refresh"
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
      Left            =   960
      TabIndex        =   2
      Top             =   720
      Width           =   2895
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "Delete"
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
      Left            =   2400
      TabIndex        =   1
      Top             =   1920
      Width           =   2175
   End
   Begin VB.ComboBox cboSelect 
      Height          =   315
      Left            =   360
      TabIndex        =   0
      Text            =   "Select Database to Delete"
      Top             =   240
      Width           =   3855
   End
End
Attribute VB_Name = "superadmin_deletedb"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdBack_Click()
Me.Hide
End Sub

Public Sub Init()
    Me.Show
    Call PopulateCSVList
End Sub

Private Sub PopulateCSVList()
    Dim strDir As String
    Dim strFile As String
    Dim fso As Object
    
    cboSelect.Clear
    strDir = App.Path  ' Current directory (exe folder)
    
    Set fso = CreateObject("Scripting.FileSystemObject")
    If fso.FolderExists(strDir) Then
        strFile = Dir(strDir & "\*.csv")
        Do While strFile <> ""
            cboSelect.AddItem strFile
            strFile = Dir
        Loop
    End If
    Set fso = Nothing
End Sub

Private Sub cmdBrowse_Click()  ' Optional refresh button
    Call PopulateCSVList
End Sub

Private Sub cmdDelete_Click()
    Dim strFilePath As String
    Dim response As Integer
    
    If cboSelect.ListIndex = -1 Then
        MsgBox "Please select a CSV file first.", vbExclamation
        Exit Sub
    End If
    
    strFilePath = App.Path & "\" & cboSelect.Text
    
    response = MsgBox("Delete " & cboSelect.Text & "?", vbYesNo + vbQuestion)
    If response = vbYes Then
        On Error GoTo DeleteError
        Kill strFilePath
        cboSelect.RemoveItem cboSelect.ListIndex
        MsgBox "File deleted successfully.", vbInformation
        Exit Sub
    End If
    Exit Sub
    
DeleteError:
    MsgBox "Error deleting file: " & Err.Description, vbCritical
End Sub

