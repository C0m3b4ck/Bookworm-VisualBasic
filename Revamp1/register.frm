VERSION 5.00
Begin VB.Form register 
   BackColor       =   &H8000000D&
   Caption         =   "Register"
   ClientHeight    =   4635
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   6570
   LinkTopic       =   "Register"
   ScaleHeight     =   4635
   ScaleWidth      =   6570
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
      Height          =   375
      Left            =   0
      TabIndex        =   11
      Top             =   2280
      Width           =   3495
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
      Height          =   1215
      Left            =   0
      TabIndex        =   10
      Top             =   3360
      Width           =   1935
   End
   Begin VB.CommandButton cmdRegister 
      Caption         =   "Register"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1215
      Left            =   4200
      TabIndex        =   9
      Top             =   3360
      Width           =   2295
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
      Height          =   1215
      Left            =   2040
      TabIndex        =   8
      Top             =   3360
      Width           =   2055
   End
   Begin VB.OptionButton optSuperadmin 
      BackColor       =   &H8000000D&
      Caption         =   "Superadmin"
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
      Left            =   2760
      TabIndex        =   7
      Top             =   2760
      Width           =   2175
   End
   Begin VB.OptionButton optAdmin 
      BackColor       =   &H8000000D&
      Caption         =   "Admin"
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
      Left            =   1320
      TabIndex        =   6
      Top             =   2760
      Width           =   1695
   End
   Begin VB.OptionButton optUser 
      BackColor       =   &H8000000D&
      Caption         =   "User"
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
      Left            =   0
      TabIndex        =   5
      Top             =   2760
      Width           =   1215
   End
   Begin VB.TextBox txtPassword 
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
      Left            =   1800
      TabIndex        =   4
      Top             =   1440
      Width           =   4695
   End
   Begin VB.TextBox txtUsername 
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
      Left            =   1800
      TabIndex        =   2
      Top             =   600
      Width           =   4695
   End
   Begin VB.Label Label3 
      BackColor       =   &H8000000D&
      Caption         =   "Password:"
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
      Left            =   0
      TabIndex        =   3
      Top             =   1440
      Width           =   1575
   End
   Begin VB.Label Label2 
      BackColor       =   &H8000000D&
      Caption         =   "Username:"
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
      Left            =   0
      TabIndex        =   1
      Top             =   600
      Width           =   1695
   End
   Begin VB.Label Label1 
      BackColor       =   &H8000000D&
      Caption         =   "Register"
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
      Left            =   2400
      TabIndex        =   0
      Top             =   0
      Width           =   1935
   End
End
Attribute VB_Name = "register"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Private gRunPath As String
Private csvFile As String
Private isPasswordHidden As Boolean

Private Function MD5Hash(ByVal S As String) As String
    MD5Hash = CryptoMd5Text(S)
End Function

Private Sub cmdBack_Click()
    Load mainmenu
    mainmenu.Show
    Unload Me
End Sub

Public Sub Init()
    Me.Show
    gRunPath = App.Path
    csvFile = gRunPath & "\users.csv"
    MsgBox "CSV File path: " & csvFile, vbOKOnly, "CSV DB PATH"

    ' Create CSV file with header if it does not exist (NEW ORDER: username_hash,password_hash,role,user_id)
    If Dir(csvFile) = "" Then
        Dim fnum As Integer
        fnum = FreeFile
        Open csvFile For Output As #fnum
        Print #fnum, "username_hash,password_hash,role,user_id"  ' status(role) is now 3rd column
        Close #fnum
        MsgBox "CSV 'database' created at: " & csvFile, vbInformation, "CSV Created"
    End If
    
    ' Clear form
    txtUsername.Text = ""
    txtPassword.Text = ""
    optSuperadmin.Value = False
    optAdmin.Value = False
    optUser.Value = False
    txtUsername.SetFocus

    ' By default hide password
    isPasswordHidden = True
    txtPassword.PasswordChar = "*"
    chkHide.Value = 1
    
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

Private Function UserExists(usernameHash As String) As Boolean
    Dim fnum As Integer
    Dim line As String
    Dim fields() As String
    UserExists = False

    If Dir(csvFile) = "" Then Exit Function

    On Error GoTo CleanUp
    fnum = FreeFile
    Open csvFile For Input As #fnum
    
    ' Skip header
    If Not EOF(fnum) Then Line Input #fnum, line
    
    Do While Not EOF(fnum)
        Line Input #fnum, line
        If Trim(line) = "" Then GoTo NextLine
        
        fields = Split(line, ",")
        If UBound(fields) >= 0 Then
            If Trim(fields(0)) = usernameHash Then  ' username_hash is now FIRST column (index 0)
                UserExists = True
                Exit Do
            End If
        End If
NextLine:
    Loop
CleanUp:
    Close #fnum
End Function

' Updated to check role in correct column (index 2 - now 3rd column)
Private Function CountSuperadmins() As Integer
    Dim fnum As Integer
    Dim line As String
    Dim fields() As String
    CountSuperadmins = 0

    If Dir(csvFile) = "" Then Exit Function

    On Error GoTo CleanUp
    fnum = FreeFile
    Open csvFile For Input As #fnum
    
    ' Skip header
    If Not EOF(fnum) Then Line Input #fnum, line
    
    Do While Not EOF(fnum)
        Line Input #fnum, line
        If Trim(line) = "" Then GoTo NextLine
        
        fields = Split(line, ",")
        If UBound(fields) >= 2 Then
            If CInt(Trim(fields(2))) = 3 Then  ' role is now 3rd column (index 2)
                CountSuperadmins = CountSuperadmins + 1
            End If
        End If
NextLine:
    Loop
CleanUp:
    Close #fnum
End Function

' Updated to save in NEW order: username_hash,password_hash,role,user_id (status 3rd)
Private Sub SaveUserRecord(usernameHash As String, passwordHash As String, userID As String, userRole As Integer)
    Dim fnum As Integer
    fnum = FreeFile
    Open csvFile For Append As #fnum
    Print #fnum, usernameHash & "," & passwordHash & "," & userRole & "," & userID  ' role now 3rd, id last
    Close #fnum
End Sub

Private Function GenerateRandomID(Length As Integer) As String
    Dim strChars As String
    Dim strID As String
    Dim i As Integer
    Dim randomIndex As Integer
    Randomize Timer
    strChars = "ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789"
    strID = ""
    For i = 1 To Length
        randomIndex = Int((Len(strChars) * Rnd) + 1)
        strID = strID & Mid(strChars, randomIndex, 1)
    Next i
    GenerateRandomID = strID
End Function

Private Sub cmdRegister_Click()
    Dim selectedRole As Integer
    Dim username As String, password As String
    Dim usernameHash As String, passwordHash As String
    Dim superadminCount As Integer

    username = Trim$(txtUsername.Text)
    password = Trim$(txtPassword.Text)

    If Len(username) = 0 Then
        MsgBox "Please enter a Username", vbOKOnly + vbCritical, "Error!"
        txtUsername.SetFocus
        Exit Sub
    End If

    If Len(password) = 0 Then
        MsgBox "Please enter a Password", vbOKOnly + vbCritical, "Error!"
        txtPassword.SetFocus
        Exit Sub
    End If

    If optSuperadmin.Value = True Then
        selectedRole = 3
    ElseIf optAdmin.Value = True Then
        selectedRole = 2
    ElseIf optUser.Value = True Then
        selectedRole = 1
    Else
        MsgBox "Please select a Role.", vbOKOnly + vbExclamation, "Error!"
        Exit Sub
    End If

    ' Enforce maximum 3 superadmins
    If selectedRole = 3 Then
        superadminCount = CountSuperadmins()
        If superadminCount >= 3 Then
            MsgBox "Maximum number of Superadmins (3) has been reached. Registration denied.", vbCritical, "Superadmin Limit"
            Exit Sub
        End If
    End If

    ' Hash username and password
    usernameHash = MD5Hash(username)
    passwordHash = MD5Hash(password)

    ' Check if user exists
    If UserExists(usernameHash) Then
        MsgBox "Username already exists, please choose another.", vbExclamation, "Duplicate Username"
        txtUsername.SetFocus
        Exit Sub
    End If

    ' Generate 6-character random User ID
    userID = GenerateRandomID(6)

    ' Save new user record (NEW ORDER: username_hash,password_hash,role,user_id)
    SaveUserRecord usernameHash, passwordHash, userID, selectedRole

    MsgBox "Registration successful! Your user ID is: " & userID, vbInformation, "Success"

    ' Clear form
    txtUsername.Text = ""
    txtPassword.Text = ""
    optSuperadmin.Value = False
    optAdmin.Value = False
    optUser.Value = False
    txtUsername.SetFocus

    ' Redirect to login form
    Load login
    login.Show
    Unload Me
End Sub

Private Sub cmdClear_Click()
    txtUsername.Text = ""
    txtPassword.Text = ""
    optSuperadmin.Value = False
    optAdmin.Value = False
    optUser.Value = False
    txtUsername.SetFocus
End Sub

