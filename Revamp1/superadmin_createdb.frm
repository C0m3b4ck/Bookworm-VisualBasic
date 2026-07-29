VERSION 5.00
Begin VB.Form superadmin_createdb 
   BackColor       =   &H8000000D&
   Caption         =   "Create Database (Superadmin)"
   ClientHeight    =   7350
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5685
   LinkTopic       =   "Form10"
   ScaleHeight     =   7350
   ScaleWidth      =   5685
   StartUpPosition =   3  'Windows Default
   Begin VB.CheckBox chkHide 
      BackColor       =   &H8000000D&
      Caption         =   "Hide Password"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   0
      TabIndex        =   18
      Top             =   1875
      Width           =   2535
   End
   Begin VB.ComboBox cboType 
      Height          =   315
      Left            =   3120
      TabIndex        =   17
      Top             =   4920
      Width           =   2535
   End
   Begin VB.ComboBox cboDB 
      Height          =   315
      Left            =   480
      TabIndex        =   15
      Top             =   6960
      Width           =   4935
   End
   Begin VB.TextBox cmdSearch 
      Height          =   495
      Left            =   1560
      TabIndex        =   14
      Top             =   6360
      Width           =   3855
   End
   Begin VB.CommandButton cmdCreate 
      Caption         =   "Create"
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
      Left            =   3840
      TabIndex        =   12
      Top             =   5520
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
      Left            =   1800
      TabIndex        =   11
      Top             =   5520
      Width           =   1935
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
      TabIndex        =   10
      Top             =   5520
      Width           =   1695
   End
   Begin VB.OptionButton chkSingleUser 
      Caption         =   "Restrict DB Access To Creator"
      Height          =   735
      Left            =   1080
      TabIndex        =   9
      Top             =   3600
      Width           =   3495
   End
   Begin VB.CheckBox chkSuperAdmin 
      Caption         =   "Superadmin"
      Height          =   495
      Left            =   3840
      TabIndex        =   7
      Top             =   2760
      Width           =   1815
   End
   Begin VB.CheckBox chkAdmin 
      Caption         =   "Admin"
      Height          =   495
      Left            =   1920
      TabIndex        =   6
      Top             =   2760
      Width           =   1815
   End
   Begin VB.CheckBox chkUser 
      Caption         =   "User"
      Height          =   495
      Left            =   120
      TabIndex        =   5
      Top             =   2760
      Width           =   1695
   End
   Begin VB.TextBox txtPassword 
      Height          =   495
      Left            =   2040
      TabIndex        =   3
      Top             =   1320
      Width           =   3375
   End
   Begin VB.TextBox txtDBName 
      Height          =   495
      Left            =   1200
      TabIndex        =   2
      Top             =   720
      Width           =   4215
   End
   Begin VB.Label Label6 
      BackColor       =   &H8000000D&
      Caption         =   "Database type:"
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
      TabIndex        =   16
      Top             =   4800
      Width           =   3015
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
      TabIndex        =   13
      Top             =   6360
      Width           =   1455
   End
   Begin VB.Label Label4 
      BackColor       =   &H8000000D&
      Caption         =   "Allow DB Access For:"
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
      Left            =   1320
      TabIndex        =   8
      Top             =   2280
      Width           =   3255
   End
   Begin VB.Label Label3 
      BackColor       =   &H8000000D&
      Caption         =   "Password:"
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
      TabIndex        =   4
      Top             =   1320
      Width           =   1935
   End
   Begin VB.Label Label2 
      BackColor       =   &H8000000D&
      Caption         =   "Name:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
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
      Width           =   1095
   End
   Begin VB.Label Label1 
      BackColor       =   &H8000000D&
      Caption         =   "Create Database"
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
      Left            =   960
      TabIndex        =   0
      Top             =   0
      Width           =   3855
   End
End
Attribute VB_Name = "superadmin_createdb"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private isPasswordHidden As Boolean

Public Sub Init()
    Me.Show
    Me.Top = 0

    ' Add options to cboType combo box in correct order
    With cboType
        .Clear ' Clear any existing items
        .AddItem "loans"
        .AddItem "readers"
        .AddItem "books"
    End With
    
    txtDBName.Text = ""
    txtPassword.Text = ""

    ' By default hide password
    isPasswordHidden = True
    txtPassword.PasswordChar = "*"
    chkHide.Value = 1
    
End Sub

Private Sub chkHide_Click()
    If chkHide.Value = 1 Then
        If isPasswordHidden = False Then
            txtPassword.PasswordChar = vbNullChar
            isPasswordHidden = True
        ElseIf isPasswordHidden = True Then
            txtPassword.PasswordChar = "*"
            isPasswordHidden = False
        End If
    Else
        If isPasswordHidden = False Then
            txtPassword.PasswordChar = vbNullChar
            isPasswordHidden = True
        ElseIf isPasswordHidden = True Then
            txtPassword.PasswordChar = "*"
            isPasswordHidden = False
        End If
    End If
End Sub

Private Sub cmdCreate_Click()
    Dim dbName As String
    Dim rawPassword As String
    Dim hashedPassword As String
    Dim ranksAllowed As String
    Dim singleUserRestrict As String
    Dim filePath As String
    Dim fileNum As Integer
    Dim headerLine As String
    Dim firstLine As String

    ' Validate database name
    dbName = Trim(txtDBName.Text)
    If dbName = "" Then
        MsgBox "Please enter a database name.", vbExclamation
        Exit Sub
    End If

    ' Validate cboType selection
    If cboType.ListIndex = -1 Then
        MsgBox "Please select a database type.", vbExclamation
        Exit Sub
    End If

    ' Build filepath with .csv suffix if missing
    If Right(dbName, 4) <> ".csv" Then
        dbName = dbName & ".csv"
    End If
    filePath = App.Path & "\" & dbName

    ' Check if file exists
    If Dir(filePath) <> "" Then
        MsgBox "Database file already exists.", vbExclamation
        Exit Sub
    End If

    ' Hash password if entered
    rawPassword = txtPassword.Text
    If Len(rawPassword) > 0 Then
        hashedPassword = CryptoMd5Text(rawPassword)
    Else
        hashedPassword = ""
    End If

    ' Collect ranks allowed
    ranksAllowed = ""
    If chkUser.Value = vbChecked Then ranksAllowed = ranksAllowed & "1"
    If chkAdmin.Value = vbChecked Then ranksAllowed = ranksAllowed & "2"
    If chkSuperAdmin.Value = vbChecked Then ranksAllowed = ranksAllowed & "3"
    If ranksAllowed = "" Then
        MsgBox "At least one rank must be allowed to view this database.", vbExclamation
        Exit Sub
    End If

    ' Single user restriction
    singleUserRestrict = IIf(chkSingleUser.Value = vbChecked, "Y", "N")

    ' Determine first line based on selected cboType item (loans, readers, or books)
    Select Case cboType.Text
        Case "loans"
            firstLine = "loans"
        Case "readers"
            firstLine = "readers"
        Case "books"
            firstLine = "books"
        Case Else
            MsgBox "Invalid database type selected.", vbCritical
            Exit Sub
    End Select

    On Error GoTo errHandler

    ' Write first line and header line: firstLine then hashedPassword,ranksAllowed,singleUserRestrict
    headerLine = EscapeCSV(hashedPassword) & "," & EscapeCSV(ranksAllowed) & "," & EscapeCSV(singleUserRestrict)

    fileNum = FreeFile
    Open filePath For Output As #fileNum
    Print #fileNum, firstLine
    Print #fileNum, headerLine
    Close #fileNum

    MsgBox "Database '" & dbName & "' created successfully at:" & vbCrLf & filePath, vbInformation
    dbsAdded = dbsAdded + 1
    Me.Hide
    Exit Sub

errHandler:
    MsgBox "Failed to create database file." & vbCrLf & "Error: " & Err.Description, vbCritical
    If fileNum <> 0 Then Close #fileNum
End Sub

Private Sub cmdCancel_Click()
    Me.Hide
End Sub

Private Sub cmdBack_Click()
    superadmin_menu.Show
    Me.Hide
End Sub

Private Sub cmdClear_Click()
    txtDBName = ""
    txtPassword = ""
    chkUser.Value = False
    chkAdmin.Value = False
    chkSuperAdmin.Value = False
    chkSingleUser.Value = False
    cboType.ListIndex = -1
End Sub

Private Sub cmdSubmit_Click()
    ' No code provided
End Sub

Private Function EscapeCSV(TextVal As String) As String
    Dim temp As String
    temp = TextVal
    If InStr(temp, """") > 0 Then
        temp = Replace(temp, """", """""")
    End If
    If InStr(temp, ",") > 0 Or InStr(temp, """") > 0 Then
        temp = """" & temp & """"
    End If
    EscapeCSV = temp
End Function

