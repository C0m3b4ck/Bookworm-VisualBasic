VERSION 5.00
Begin VB.Form language_menu 
   BackColor       =   &H8000000D&
   Caption         =   "Settings"
   ClientHeight    =   3090
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   ScaleHeight     =   3090
   ScaleWidth      =   4680
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdExit 
      Caption         =   "Exit"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   24
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1095
      Left            =   0
      TabIndex        =   3
      Top             =   1920
      Width           =   2175
   End
   Begin VB.CommandButton cmdSubmit 
      Caption         =   "OK"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   24
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1095
      Left            =   2280
      TabIndex        =   2
      Top             =   1920
      Width           =   2295
   End
   Begin VB.ListBox lstLanguages 
      Height          =   1035
      Left            =   240
      TabIndex        =   1
      Top             =   720
      Width           =   4215
   End
   Begin VB.Label Label1 
      BackColor       =   &H8000000D&
      Caption         =   "Select language:"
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
      Left            =   360
      TabIndex        =   0
      Top             =   0
      Width           =   4095
   End
End
Attribute VB_Name = "language_menu"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdExit_Click()
Dim answer As Integer
answer = MsgBox("Are you sure you want to exit Bookworm?", vbQuestion + vbYesNo, "Sure you want to exit Bookworm?")
If answer = vbYes Then
    MsgBox "Bye from Bookworm!", vbOKOnly, "Bye from Bookworm!"
    End
Else
    MsgBox "Returning to menu...", vbOKOnly, "Returning to menu..."
    
End If
End Sub

Private Sub cmdSubmit_Click()
'load settings if it exists
Dim settingsPath As String
settingsPath = App.Path & "\settings.txt"
If Dir(settingsPath) <> "" Then
    Call LoadSettings
End If

If lstLanguages.ListIndex >= 0 Then
    
    Dim selectedLang As String
    selectedLang = LanguageFiles(lstLanguages.ListIndex + 1)
    
    If defaultLanguage = "" Then
        Dim answer As Integer
        
        If MsgBox("Do you want to set " & selectedLang & " as default language?" & vbNewLine & "You will be able to change it in settings.", vbYesNo) = vbYes Then
            defaultLanuage = selectedLang
            
            Call SaveSettings(False)
        End If
    End If
    
    MsgBox "Selected language: " & lstLanguages.List(lstLanguages.ListIndex)
    
    Call SaveSettings(True)
    Call LoadTextData(selectedLang)
    
    'hide and open mainmenu
    mainmenu.Init
    Me.Hide
Else
    MsgBox "Please select a language!", vbExclamation
End If
End Sub

Private Sub Form_Load()

Call WriteChangelog

'load settings if it exists
Dim settingsPath As String
settingsPath = App.Path & "\settings.txt"
If Dir(settingsPath) <> "" Then
    Call LoadSettings
End If

'check if defaultLanguage is not empty
If defaultLanguage <> "" Then
    MsgBox "Default language selected: " & defaultLanguage, vbInformation
    Me.Hide
    mainmenu.Init
End If

Dim language_path As String
language_path = App.Path & "\languages\"

'find languages
Call FindTxtFilesWithWord("language", lstLanguages, language_path)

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
    Call FindTxtFilesWithWord("language", lstLanguages, language_path)
End If

End Sub
