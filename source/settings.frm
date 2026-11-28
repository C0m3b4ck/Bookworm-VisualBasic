VERSION 5.00
Begin VB.Form settings 
   BackColor       =   &H8000000D&
   Caption         =   "Settings"
   ClientHeight    =   3495
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   ScaleHeight     =   3495
   ScaleWidth      =   4680
   StartUpPosition =   3  'Windows Default
   Begin VB.CheckBox chkLoans 
      BackColor       =   &H8000000D&
      Caption         =   "Check1"
      Height          =   255
      Left            =   2280
      TabIndex        =   13
      Top             =   2280
      Width           =   255
   End
   Begin VB.CheckBox chkSameID 
      BackColor       =   &H8000000D&
      Caption         =   "Check1"
      Height          =   255
      Left            =   3120
      TabIndex        =   11
      Top             =   1920
      Width           =   255
   End
   Begin VB.CheckBox chkNetworking 
      BackColor       =   &H8000000D&
      Caption         =   "Check1"
      Height          =   255
      Left            =   2880
      TabIndex        =   9
      Top             =   1560
      Width           =   255
   End
   Begin VB.ListBox lstDefaultLanguage 
      Height          =   255
      Left            =   2280
      TabIndex        =   7
      Top             =   720
      Width           =   2295
   End
   Begin VB.CommandButton cmdSubmit 
      Caption         =   "Submit"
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
      Left            =   3120
      TabIndex        =   6
      Top             =   2760
      Width           =   1455
   End
   Begin VB.CommandButton cmdDefaultSettings 
      Caption         =   "Default Settings"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   1560
      TabIndex        =   5
      Top             =   2760
      Width           =   1455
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
      Left            =   0
      TabIndex        =   4
      Top             =   2760
      Width           =   1455
   End
   Begin VB.CheckBox chkSaveWorklogs 
      BackColor       =   &H8000000D&
      Caption         =   "Check1"
      Height          =   375
      Left            =   2400
      TabIndex        =   3
      Top             =   1080
      Width           =   255
   End
   Begin VB.Label Label6 
      BackColor       =   &H8000000D&
      Caption         =   "Check loans Y/N:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   0
      TabIndex        =   12
      Top             =   2280
      Width           =   2175
   End
   Begin VB.Label Label5 
      BackColor       =   &H8000000D&
      Caption         =   "Allow same book IDs Y/N"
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
      TabIndex        =   10
      Top             =   1920
      Width           =   3135
   End
   Begin VB.Label Label4 
      BackColor       =   &H8000000D&
      Caption         =   "Enable networking Y/N"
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
      TabIndex        =   8
      Top             =   1560
      Width           =   2775
   End
   Begin VB.Label Label3 
      BackColor       =   &H8000000D&
      Caption         =   "Save worklogs Y/N"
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
      TabIndex        =   2
      Top             =   1080
      Width           =   2295
   End
   Begin VB.Label Label2 
      BackColor       =   &H8000000D&
      Caption         =   "Default language:"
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
      TabIndex        =   1
      Top             =   720
      Width           =   2175
   End
   Begin VB.Label Label1 
      BackColor       =   &H8000000D&
      Caption         =   "Settings"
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
      Left            =   1440
      TabIndex        =   0
      Top             =   0
      Width           =   1935
   End
End
Attribute VB_Name = "settings"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdBack_Click()
Me.Hide
End Sub

Private Sub cmdDefaultSettings_Click()

'restoring default settings
If MsgBox("Restore default settings?", vbYesNo) = vbYes Then
    chkSaveWorklogs.Value = 1
    lstDefaultLanguage.AddItem "English-US"
    lstDefaultLanguage.ListIndex = 0
    chkNetworking.Value = 0
    chkSameID.Value = 0
    chkLoans.Value = 1
    
    'save and load settings (reset)
    Call SaveDefaultSettings(False)
    Call LoadSettings
    
    MsgBox "Default settings restored!", vbInformation

End If
End Sub

Public Sub Init()
Me.Show

'populate cboBox with languages
    Dim language_path As String
    language_path = App.Path & "\languages\"
    
    'find languages
    Call FindTxtFilesWithWord("language", lstDefaultLanguage, language_path)
    
    'check if English-US exists, if not - recreate
    Dim englishus_path As String
    englishus_path = App.Path & "\" & "englishus.txt"
    englishus_languages = language_path & "\" & "englishus.txt"
    
    'check if language folder exists
    If Dir(language_path, vbDirectory) = "" Then
        MsgBox "Language folder not found! Creating folder at:" & vbNewLine & language_path, vbInformation
        MkDir App.Path & "\languages\"
    End If
    
    
    If Not Dir(englishus_languages) <> "" Then
        MsgBox "English-US not found! Recreating language file...", vbInformation
        
        'creation logic
        CreateTextFile ("englishus")
        Call WriteLineToFile("englishus", _
        "language" & vbNewLine & _
        "English US" & vbNewLine & _
        "Western" & vbNewLine & _
        "testlinehere,10,True" & vbNewLine _
        )
        
        'move to \languages\ folder
        FileCopy englishus_path, language_path & Dir(englishus_path)
        Kill englishus_path
        
        'after creating, refresh language list to be included
        Call FindTxtFilesWithWord("language", lstDefaultLanguage, language_path)
    End If
End Sub

Private Sub cmdSubmit_Click()
'save worklogs
If chkSaveWorklogs.Value = 1 Then
    saveWorklogs = "True"
ElseIf chkSaveWorklogs.Value = 0 Then
    saveWorklogs = "False"
End If

defaultLanguage = lstDefaultLanguage.Text

If chkNetworking.Value = 1 Then
    enableNetworking = "True"
ElseIf chkNetworking.Value = 0 Then
    enableNetworking = "False"
End If

If chkSameID.Value = 1 Then
    enableSameIDs = "True"
ElseIf chkSameID.Value = 0 Then
    enableSameIDs = "False"
End If

If chkLoans.Value = 1 Then
    checkLoans = "True"
ElseIf chkLoans.Value = 0 Then
    checkLoans = "False"
End If

If MsgBox("Selected default language: " & defaultLanguage & vbNewLine & _
"Save worklogs: " & saveWorklogs & vbNewLine & _
"Enabled networking: " & enableNetworking & vbNewLine & _
"Enabled same IDs: " & enableSameIDs & vbNewLine & _
"Checking loans: " & checkLoans & vbNewLine & _
"SAVE SETTINGS??? Y/N: ", vbYesNo) = vbYes Then
    SaveSettings (True)
End If

End Sub

