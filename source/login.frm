VERSION 5.00
Begin VB.Form login 
   BackColor       =   &H8000000D&
   Caption         =   "Login"
   ClientHeight    =   3465
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5580
   LinkTopic       =   "Form10"
   ScaleHeight     =   3465
   ScaleWidth      =   5580
   StartUpPosition =   3  'Windows Default
   Begin VB.CheckBox chkHide 
      BackColor       =   &H8000000D&
      Caption         =   "Hide/Show Password"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   120
      TabIndex        =   8
      Top             =   2040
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
      TabIndex        =   7
      Top             =   2640
      Width           =   1815
   End
   Begin VB.CommandButton cmdClear 
      Caption         =   "Clear"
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
      Left            =   2040
      TabIndex        =   6
      Top             =   2640
      Width           =   1815
   End
   Begin VB.CommandButton cmdSubmit 
      Caption         =   "Log in"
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
      Left            =   3960
      TabIndex        =   5
      Top             =   2640
      Width           =   1575
   End
   Begin VB.TextBox txtPassword 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   2160
      TabIndex        =   4
      Top             =   1320
      Width           =   3375
   End
   Begin VB.TextBox txtUsername 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   2160
      TabIndex        =   3
      Top             =   600
      Width           =   3375
   End
   Begin VB.Label Label3 
      BackColor       =   &H8000000D&
      Caption         =   "Password: "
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
      Left            =   120
      TabIndex        =   2
      Top             =   1320
      Width           =   1935
   End
   Begin VB.Label Label2 
      BackColor       =   &H8000000D&
      Caption         =   "Username:"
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
      Left            =   120
      TabIndex        =   1
      Top             =   600
      Width           =   1935
   End
   Begin VB.Label Label1 
      BackColor       =   &H8000000D&
      Caption         =   "Login"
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
      Left            =   2400
      TabIndex        =   0
      Top             =   0
      Width           =   1455
   End
End
Attribute VB_Name = "login"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private gRunPath As String
Private csvFile As String
Private isPasswordHidden As Boolean

Private Sub cmdBack_Click()
    mainmenu.Show
    Me.Hide
End Sub

Public Sub Init()
    
    Me.Show
    gRunPath = App.Path
    csvFile = gRunPath & "\users.csv"
    
    ' By default hide password
    isPasswordHidden = True
    txtPassword.PasswordChar = "*"
    chkHide.Value = 1
    
     'clear all fields
    txtPassword.Text = ""
    txtUsername.Text = ""
    
    If Dir(csvFile) = "" Then
        MsgBox "User database file not found!", vbCritical, "Error"
        register.Init
        Me.Hide
        Exit Sub
    End If
    
    
End Sub

Private Sub chkHide_Click()
    If chkHide.Value = 1 Then
            txtPassword.PasswordChar = "*"
            isPasswordHidden = True
    ElseIf chkHide.Value < 1 Then
            txtPassword.PasswordChar = vbNullChar
            isPasswordHidden = False
    End If
End Sub

Private Sub cmdClear_Click()
txtPassword.Text = ""
txtUsername.Text = ""
End Sub

Private Sub cmdSubmit_Click()
    Dim username As String
    Dim password As String
    Dim usernameHash As String
    Dim passwordHash As String
    Dim fnum As Integer
    Dim line As String
    Dim fields() As String
    Dim found As Boolean
    Dim userRole As Integer
    
    username = Trim$(txtUsername.Text)
    password = Trim$(txtPassword.Text)
    
    If Len(username) = 0 Then
        MsgBox "Please enter username.", vbExclamation, "Input Required"
        txtUsername.SetFocus
        Exit Sub
    End If
    
    If Len(password) = 0 Then
        MsgBox "Please enter password.", vbExclamation, "Input Required"
        txtPassword.SetFocus
        Exit Sub
    End If
    
    usernameHash = CryptoMd5Text(username)
    passwordHash = CryptoMd5Text(password)
    
    found = False
    fnum = FreeFile
    
    On Error GoTo errHandler
    
    Open csvFile For Input As #fnum
    
    ' Skip header line if exists
    If Not EOF(fnum) Then
        Line Input #fnum, line
        ' Check if first line is header (contains "username" or similar)
        If InStr(1, LCase(line), "username", vbTextCompare) > 0 Then
            ' Header found, continue
        Else
            ' No header or not recognized, rewind for data
            Seek #fnum, 1
        End If
    End If
    
    Do While Not EOF(fnum)
        Line Input #fnum, line
        
        ' Skip empty lines
        If Trim$(line) = "" Then GoTo NextLine
        
        fields = Split(line, ",")
        If UBound(fields) >= 2 Then
            If Trim$(fields(0)) = usernameHash And Trim$(fields(1)) = passwordHash Then
                found = True
                userRole = Val(fields(2)) ' Use Val instead of CInt for safety
                Exit Do
            End If
        End If
NextLine:
    Loop
    
    Close #fnum
    
    If found Then
        Select Case userRole
            Case 3
                currentUsername = txtUsername.Text
                MsgBox "Welcome Superadmin " & currentUsername & "!", vbInformation, "Login Success"
                userStatus = 3
                superadmin_menu.Init
                timeStart = GetTimestamp()
                Me.Hide
            Case 2
                currentUsername = txtUsername.Text
                MsgBox "Welcome Admin " & currentUsername & "!", vbInformation, "Login Success"
                userStatus = 2
                admin_menu.Init
                timeStart = GetTimestamp()
                Me.Hide
            Case 1
                currentUsername = txtUsername.Text
                MsgBox "Welcome User " & currentUsername & "!", vbInformation, "Login Success"
                userStatus = 1
                user_menu.Init
                timeStart = GetTimestamp()
                Me.Hide
            Case Else
                MsgBox "Unknown role. Access denied.", vbCritical, "Login Failed"
                txtPassword.Text = ""
                txtPassword.SetFocus
        End Select
    Else
        MsgBox "Invalid username or password.", vbCritical, "Login Failed"
        txtPassword.Text = ""
        txtPassword.SetFocus
    End If
    Exit Sub
    
errHandler:
    MsgBox "Error accessing user data file: " & Err.Description, vbCritical, "Error"
    If fnum > 0 Then Close #fnum
    'txtPassword.Text = ""
    'txtPassword.SetFocus
End Sub

Private Sub cmdCancel_Click()
    
End Sub

