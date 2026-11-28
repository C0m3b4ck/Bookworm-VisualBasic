VERSION 5.00
Begin VB.Form superadmin_manage_readers 
   BackColor       =   &H8000000D&
   Caption         =   "Manage Readers"
   ClientHeight    =   7935
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   6495
   LinkTopic       =   "Form10"
   ScaleHeight     =   7935
   ScaleWidth      =   6495
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdGradeDown 
      Caption         =   "Grade Down Readers"
      Height          =   615
      Left            =   2640
      TabIndex        =   24
      Top             =   7200
      Width           =   855
   End
   Begin VB.CommandButton cmdGradeUp 
      Caption         =   "Grade Up Readers"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   1440
      TabIndex        =   23
      Top             =   7200
      Width           =   1095
   End
   Begin VB.CommandButton cmdBack2 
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
      Left            =   0
      TabIndex        =   22
      Top             =   7200
      Width           =   1335
   End
   Begin VB.TextBox txtClass 
      Height          =   495
      Left            =   1800
      TabIndex        =   20
      Top             =   2520
      Width           =   3735
   End
   Begin VB.ComboBox cboDB 
      Height          =   315
      Left            =   2040
      TabIndex        =   19
      Text            =   "Database Selection"
      Top             =   4560
      Width           =   3495
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "Edit Reader"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   5040
      TabIndex        =   17
      Top             =   7200
      Width           =   1455
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "Delete Reader"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   3600
      TabIndex        =   16
      Top             =   7200
      Width           =   1335
   End
   Begin VB.TextBox txtSearch 
      Height          =   495
      Left            =   2040
      TabIndex        =   13
      Top             =   5040
      Width           =   3495
   End
   Begin VB.CommandButton cmdSubmit 
      Caption         =   "Add Reader"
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
      Left            =   4080
      TabIndex        =   12
      Top             =   3120
      Width           =   2295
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
      Height          =   735
      Left            =   2040
      TabIndex        =   11
      Top             =   3120
      Width           =   1935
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
      Left            =   0
      TabIndex        =   10
      Top             =   3120
      Width           =   1935
   End
   Begin VB.ComboBox cboReaders 
      Height          =   315
      Left            =   2040
      TabIndex        =   8
      Text            =   "Reader Selection"
      Top             =   6600
      Width           =   3975
   End
   Begin VB.ListBox listReaders 
      Height          =   840
      Left            =   360
      TabIndex        =   7
      Top             =   5640
      Width           =   5175
   End
   Begin VB.TextBox txtGrade 
      Height          =   495
      Left            =   1800
      TabIndex        =   4
      Top             =   1920
      Width           =   3735
   End
   Begin VB.TextBox txtSurname 
      Height          =   495
      Left            =   1800
      TabIndex        =   3
      Top             =   1320
      Width           =   3735
   End
   Begin VB.TextBox txtName 
      Height          =   495
      Left            =   1800
      TabIndex        =   2
      Top             =   720
      Width           =   3735
   End
   Begin VB.Label lblFocus 
      BackColor       =   &H8000000D&
      Height          =   495
      Left            =   0
      TabIndex        =   25
      Top             =   0
      Width           =   975
   End
   Begin VB.Label Label9 
      BackColor       =   &H8000000D&
      Caption         =   "Class:"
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
      Left            =   480
      TabIndex        =   21
      Top             =   2520
      Width           =   1215
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Caption         =   "Databases:"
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
      TabIndex        =   18
      Top             =   4440
      Width           =   1935
   End
   Begin VB.Label Label7 
      BackColor       =   &H8000000D&
      Caption         =   "Select Reader for Editing:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   0
      TabIndex        =   15
      Top             =   6600
      Width           =   2055
   End
   Begin VB.Label Label6 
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
      Left            =   600
      TabIndex        =   14
      Top             =   5040
      Width           =   1335
   End
   Begin VB.Label Label5 
      BackColor       =   &H8000000D&
      Caption         =   "Reader List"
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
      Left            =   2160
      TabIndex        =   9
      Top             =   3960
      Width           =   2175
   End
   Begin VB.Label Label4 
      BackColor       =   &H8000000D&
      Caption         =   "Grade:"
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
      Left            =   480
      TabIndex        =   6
      Top             =   1920
      Width           =   1215
   End
   Begin VB.Label Label3 
      BackColor       =   &H8000000D&
      Caption         =   "Surname:"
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
      TabIndex        =   5
      Top             =   1320
      Width           =   1695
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
      Height          =   495
      Left            =   600
      TabIndex        =   1
      Top             =   720
      Width           =   1095
   End
   Begin VB.Label Label1 
      BackColor       =   &H8000000D&
      Caption         =   "Manage Readers"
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
      Left            =   1080
      TabIndex        =   0
      Top             =   0
      Width           =   4215
   End
End
Attribute VB_Name = "superadmin_manage_readers"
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

Private Sub cmdBack2_Click()
If userStatus = 2 Then
    admin_menu.Show
    Me.Hide
ElseIf userStatus = 3 Then
    superadmin_menu.Show
    Me.Hide
End If
End Sub

Private Sub cmdClear_Click()
    txtName = ""
    txtSurname = ""
    txtGrade = ""
    txtClass = ""
End Sub

' Helper function to check if the first human-readable line of a CSV file contains "readers"
Private Function CsvFileHasReadersInFirstLine(fileName As String) As Boolean
    Dim fileNum As Integer
    Dim line As String
    CsvFileHasReadersInFirstLine = False

    If Len(Dir(App.Path & "\" & fileName)) = 0 Then Exit Function
    fileNum = FreeFile
    Open App.Path & "\" & fileName For Input As #fileNum
    Do While Not EOF(fileNum)
        Line Input #fileNum, line
        line = Trim(line)
        If line <> "" Then
            ' Check if line contains "readers" case-insensitive
            If InStr(1, LCase(line), "readers") > 0 Then
                CsvFileHasReadersInFirstLine = True
            End If
            Exit Do
        End If
    Loop
    Close #fileNum
End Function

Public Sub Init()
    
    Me.Show
    Dim fileName As String
    Dim i As Integer
    Dim dbFound As Boolean
    Dim firstReadersFile As String
    Dim allowedStatuses As Variant
    allowedStatuses = Array("borrowed", "lost", "available", "removed from library", "not for lending")
    
    ' List all csv files in the directory
    fileName = Dir(App.Path & "\*.csv")
    i = 0
    Do While fileName <> ""
        If LCase(fileName) <> "users.csv" And LCase(fileName) <> LCase(categoriesFile) Then
            ReDim Preserve csvFiles(i)
            csvFiles(i) = fileName
            i = i + 1
        End If
        fileName = Dir()
    Loop

    ' Check for CSV database files
    dbFound = False
    firstReadersFile = ""
If i = 0 Then
    If userStatus = 3 Then
        MsgBox "No DB Found!", vbOKOnly, "No DB Found!"
        superadmin_createdb.Init
    Else
        MsgBox "No DB found! Request DB from Superadmin!", vbExclamation
        Unload Me
    End If
Else
    If UBound(csvFiles) >= 0 Then
        For i = 0 To UBound(csvFiles)
            ' Already excluded users.csv and categoriesFile above
            dbFound = True
            If firstReadersFile = "" Then
                If CsvFileHasReadersInFirstLine(csvFiles(i)) Then
                    firstReadersFile = csvFiles(i)
                End If
            End If
        Next i
    End If
End If
    If Not dbFound Then
        MsgBox "No database file found. Please create a database.", vbExclamation
        superadmin_createdb.Init
        Exit Sub
    End If

    ' Populate ComboBox with CSV files except categories.csv and users.csv
    cboDB.Clear
    For i = 0 To UBound(csvFiles)
        If LCase(csvFiles(i)) <> LCase(categoriesFile) And LCase(csvFiles(i)) <> "users.csv" Then
            cboDB.AddItem csvFiles(i)
        End If
    Next i

    ' If found a CSV with "readers" in first line, select it by default and inform user
    If firstReadersFile <> "" Then
        cboDB.Text = firstReadersFile
        currentFile = firstReadersFile
        MsgBox "Database '" & firstReadersFile & "' selected automatically (contains 'readers' in first line).", vbInformation
    Else
        ' Select first listed CSV anyway
        If cboDB.ListCount > 0 Then
            cboDB.ListIndex = 0
            currentFile = cboDB.Text
        Else
            currentFile = ""
        End If
    End If

    ' Populate cboStatus with allowed statuses
    'cboStatus.Clear
    'Dim status As Variant
    'For Each status In allowedStatuses
    '    cboStatus.AddItem status
    'Next status

    ' Load CSV list and readers list from the selected file if any
    If currentFile <> "" Then
        LoadCSVList currentFile
        LoadReadersList currentFile
    End If
End Sub

Private Sub cboDB_Click()
    currentFile = cboDB.Text
    txtSearch.Text = ""
    LoadCSVList currentFile
    LoadReadersList currentFile
    ClearReaderFields
End Sub

Private Sub cmdGradeDown_Click()
If userStatus = 3 Then
    If MsgBox("Are you sure you want to grade down all readers? This should not be done very often...", vbYesNo) = vbYes Then
        If cboDB.Text = "" Then
            MsgBox "Please select a database file.", vbExclamation
            Exit Sub
        End If
        
        Dim csvFile As String
        csvFile = App.Path & "\" & cboDB.Text
        
        If Dir(csvFile) = "" Then
            MsgBox "Database file not found: " & csvFile, vbExclamation
            Exit Sub
        End If
        
        Dim tempFile As String
        tempFile = App.Path & "\temp_grades_down.csv"
        
        ' Read and process CSV
        Dim fileNumIn As Integer, fileNumOut As Integer
        Dim line As String, newLine As String
        Dim fields() As String
        Dim name As String, surname As String, grade As String, class As String
        Dim newGrade As Integer
        
        fileNumIn = FreeFile
        fileNumOut = FreeFile + 1
        
        Open csvFile For Input As #fileNumIn
        Open tempFile For Output As #fileNumOut
        
        Do While Not EOF(fileNumIn)
            Line Input #fileNumIn, line
            
            If line <> "" Then
                fields = Split(line, ",")
                
                If UBound(fields) >= 3 Then
                    ' Trim quotes from fields if present
                    name = Trim(fields(0))
                    If Left(name, 1) = """" And Right(name, 1) = """" Then
                        name = Mid(name, 2, Len(name) - 2)
                    End If
                    
                    surname = Trim(fields(1))
                    If Left(surname, 1) = """" And Right(surname, 1) = """" Then
                        surname = Mid(surname, 2, Len(surname) - 2)
                    End If
                    
                    grade = Trim(fields(2))
                    If Left(grade, 1) = """" And Right(grade, 1) = """" Then
                        grade = Mid(grade, 2, Len(grade) - 2)
                    End If
                    
                    class = Trim(fields(3))
                    If Left(class, 1) = """" And Right(class, 1) = """" Then
                        class = Mid(class, 2, Len(class) - 2)
                    End If
                    
                    ' Convert grade to number and subtract 1
                    If IsNumeric(grade) Then
                        newGrade = CInt(grade) - 1
                        ' Don't allow grades below 0
                        If newGrade < 0 Then newGrade = 0
                        newLine = EscapeCSV(name) & "," & EscapeCSV(surname) & "," & newGrade & "," & EscapeCSV(class)
                    Else
                        newLine = line ' Keep original if grade not numeric
                    End If
                Else
                    newLine = line ' Keep original line if wrong format
                End If
            Else
                newLine = line
            End If
            
            Print #fileNumOut, newLine
        Loop
        
        Close #fileNumIn
        Close #fileNumOut
        
        ' Replace original file
        Kill csvFile
        Name tempFile As csvFile
        
        MsgBox "All grades decreased by 1 successfully! Please refresh to see changes!", vbInformation
        majorOperations = majorOperations + 1
    End If
Else
    MsgBox "Feature allowed for superadmins only!", vbExclamation
End If
End Sub


Private Sub cmdGradeUp_Click()
'check for superadmin
If userStatus = 3 Then
    If MsgBox("Are you sure you want to grade up all readers? This should not be done very often...", vbYesNo) = vbYes Then
    
        If cboDB.Text = "" Then
            MsgBox "Please select a database file.", vbExclamation
            Exit Sub
        End If
        
        Dim csvFile As String
        csvFile = App.Path & "\" & cboDB.Text
        
        If Dir(csvFile) = "" Then
            MsgBox "Database file not found: " & csvFile, vbExclamation
            Exit Sub
        End If
        
        Dim tempFile As String
        tempFile = App.Path & "\temp_grades.csv"
        
        ' Read and process CSV
        Dim fileNumIn As Integer, fileNumOut As Integer
        Dim line As String, newLine As String
        Dim fields() As String
        Dim name As String, surname As String, grade As String, class As String
        Dim newGrade As Integer
        
        fileNumIn = FreeFile
        fileNumOut = FreeFile + 1
        
        Open csvFile For Input As #fileNumIn
        Open tempFile For Output As #fileNumOut
        
        Do While Not EOF(fileNumIn)
            Line Input #fileNumIn, line
            
            If line <> "" Then
                fields = Split(line, ",")
                
                If UBound(fields) >= 3 Then
                    ' Trim quotes from fields if present
                    name = Trim(fields(0))
                    If Left(name, 1) = """" And Right(name, 1) = """" Then
                        name = Mid(name, 2, Len(name) - 2)
                    End If
                    
                    surname = Trim(fields(1))
                    If Left(surname, 1) = """" And Right(surname, 1) = """" Then
                        surname = Mid(surname, 2, Len(surname) - 2)
                    End If
                    
                    grade = Trim(fields(2))
                    If Left(grade, 1) = """" And Right(grade, 1) = """" Then
                        grade = Mid(grade, 2, Len(grade) - 2)
                    End If
                    
                    class = Trim(fields(3))
                    If Left(class, 1) = """" And Right(class, 1) = """" Then
                        class = Mid(class, 2, Len(class) - 2)
                    End If
                    
                    ' Convert grade to number and add 1
                    If IsNumeric(grade) Then
                        newGrade = CInt(grade) + 1
                        newLine = EscapeCSV(name) & "," & EscapeCSV(surname) & "," & newGrade & "," & EscapeCSV(class)
                    Else
                        newLine = line ' Keep original if grade not numeric
                    End If
                Else
                    newLine = line ' Keep original line if wrong format
                End If
            Else
                newLine = line
            End If
            
            Print #fileNumOut, newLine
        Loop
        
        Close #fileNumIn
        Close #fileNumOut
        
        ' Replace original file
        Kill csvFile
        Name tempFile As csvFile
        
        MsgBox "All grades increased by 1 successfully! Please refresh to see changes!", vbInformation
        majorOperations = majorOperations + 1
    End If
Else
    MsgBox "Only Superadmins can access this feature!", vbExclamation
End If
End Sub

Private Sub cmdSubmit_Click()
    If currentFile = "" Then
        MsgBox "Please select a database file."
        Exit Sub
    End If

    If Trim(txtName.Text) = "" Or Trim(txtSurname.Text) = "" Then
        MsgBox "Name and Surname are required."
        Exit Sub
    End If

    Dim line As String
    line = EscapeCSV(txtName.Text) & "," & EscapeCSV(txtSurname.Text) & "," & EscapeCSV(txtGrade.Text) & "," & EscapeCSV(txtClass.Text)

    Dim fileNum As Integer
    fileNum = FreeFile
    Open App.Path & "\" & currentFile For Append As #fileNum
    Print #fileNum, line
    Close #fileNum

    MsgBox "Reader added successfully."
    readersAdded = readersAdded + 1

    ClearReaderFields
    LoadCSVList currentFile
    LoadReadersList currentFile
End Sub

Private Sub Timer1_Timer()

End Sub

Private Sub txtSearch_Change()
    FilterCSVList currentFile, txtSearch.Text
End Sub

Private Sub LoadCSVList(fileName As String)
    Dim fileNum As Integer
    Dim line As String
    Dim lines() As String
    Dim count As Long

    listReaders.Clear
    If Len(Dir(App.Path & "\" & fileName)) = 0 Then Exit Sub

    fileNum = FreeFile
    Open App.Path & "\" & fileName For Input As #fileNum
    count = 0
    Do While Not EOF(fileNum)
        Line Input #fileNum, line
        ReDim Preserve lines(count)
        lines(count) = line
        count = count + 1
    Loop
    Close #fileNum

    Dim i As Long
    For i = 0 To count - 1
        listReaders.AddItem lines(i)
    Next i
End Sub

Private Sub FilterCSVList(fileName As String, keyword As String)
    Dim fileNum As Integer
    Dim line As String

    listReaders.Clear
    If Len(Dir(App.Path & "\" & fileName)) = 0 Then Exit Sub

    If keyword = "" Then
        LoadCSVList fileName
        Exit Sub
    End If

    fileNum = FreeFile
    Open App.Path & "\" & fileName For Input As #fileNum
    Do While Not EOF(fileNum)
        Line Input #fileNum, line
        If InStr(1, line, keyword, vbTextCompare) > 0 Then
            listReaders.AddItem line
        End If
    Loop
    Close #fileNum
End Sub

Private Sub LoadReadersList(fileName As String)
    Dim fileNum As Integer
    Dim line As String
    Dim parts() As String

    cboReaders.Clear
    If Len(Dir(App.Path & "\" & fileName)) = 0 Then Exit Sub

    fileNum = FreeFile
    Open App.Path & "\" & fileName For Input As #fileNum
    Do While Not EOF(fileNum)
        Line Input #fileNum, line
        parts = Split(line, ",")
        If UBound(parts) >= 1 Then
            ' Show "Name Surname" in the combo box for selection
            cboReaders.AddItem RemoveQuotes(parts(0)) & " " & RemoveQuotes(parts(1))
        End If
    Loop
    Close #fileNum
End Sub

Private Sub cboReaders_Click()
    Dim fileNum As Integer
    Dim line As String
    Dim parts() As String
    Dim selectedNameSurname As String

    If cboReaders.ListIndex = -1 Then Exit Sub
    selectedNameSurname = cboReaders.Text

    fileNum = FreeFile
    Open App.Path & "\" & currentFile For Input As #fileNum

    Do While Not EOF(fileNum)
        Line Input #fileNum, line
        parts = Split(line, ",")
        If UBound(parts) >= 2 Then
            If selectedNameSurname = RemoveQuotes(parts(0)) & " " & RemoveQuotes(parts(1)) Then
                txtName.Text = RemoveQuotes(parts(0))
                txtSurname.Text = RemoveQuotes(parts(1))
                txtGrade.Text = RemoveQuotes(parts(2))
                txtClass.Text = RemoveQuotes(parts(3))
                Exit Do
            End If
        End If
    Loop
    Close #fileNum
End Sub

Private Sub cmdDelete_Click()
    Dim lines() As String
    Dim fileNum As Integer
    Dim line As String
    Dim count As Long
    Dim i As Long
    Dim newLines() As String

    If cboReaders.ListIndex = -1 Then
        MsgBox "Please select a reader to delete."
        Exit Sub
    End If

    If MsgBox("Are you sure you want to delete the selected reader?", vbYesNo + vbQuestion) = vbNo Then Exit Sub

    fileNum = FreeFile
    Open App.Path & "\" & currentFile For Input As #fileNum
    count = 0
    Do While Not EOF(fileNum)
        Line Input #fileNum, line
        ReDim Preserve lines(count)
        lines(count) = line
        count = count + 1
    Loop
    Close #fileNum

    Dim nameToDelete As String
    Dim surnameToDelete As String
    Dim parts() As String

    parts = Split(cboReaders.Text, " ")
    nameToDelete = parts(0)
    surnameToDelete = ""
    If UBound(parts) >= 1 Then
        surnameToDelete = parts(1)
    End If

    Dim newCount As Long
    newCount = 0

    For i = 0 To count - 1
        parts = Split(lines(i), ",")
        If UBound(parts) >= 1 Then
            If Not (RemoveQuotes(parts(0)) = nameToDelete And RemoveQuotes(parts(1)) = surnameToDelete) Then
                ReDim Preserve newLines(newCount)
                newLines(newCount) = lines(i)
                newCount = newCount + 1
            End If
        End If
    Next i

    fileNum = FreeFile
    Open App.Path & "\" & currentFile For Output As #fileNum
    For i = 0 To newCount - 1
        Print #fileNum, newLines(i)
    Next i
    Close #fileNum

    MsgBox "Reader deleted successfully."
    readersRemoved = readersRemoved + 1

    LoadCSVList currentFile
    LoadReadersList currentFile
    ClearReaderFields
End Sub

Private Sub cmdEdit_Click()
    If cboReaders.ListIndex = -1 Then
        MsgBox "Please select a reader to edit."
        Exit Sub
    End If

    If Trim(txtName.Text) = "" Or Trim(txtSurname.Text) = "" Then
        MsgBox "Name and Surname are required."
        Exit Sub
    End If

    Dim fileNum As Integer
    Dim lines() As String
    Dim line As String
    Dim count As Long
    Dim i As Long
    Dim selectedTitle As String
    
    selectedTitle = cboReaders.Text
    Dim editedLine As String
    editedLine = EscapeCSV(txtName.Text) & "," & EscapeCSV(txtSurname.Text) & "," & EscapeCSV(txtGrade.Text) & "," & EscapeCSV(txtClass.Text)

    ' Read all lines into array
    fileNum = FreeFile
    Open App.Path & "\" & currentFile For Input As #fileNum
    count = 0
    Do While Not EOF(fileNum)
        Line Input #fileNum, line
        ReDim Preserve lines(count)
        lines(count) = line
        count = count + 1
    Loop
    Close #fileNum

    ' Find and replace the matching reader line
    For i = 0 To count - 1
        Dim parts() As String
        parts = Split(lines(i), ",")
        If UBound(parts) >= 0 Then
            If RemoveQuotes(Trim(parts(0))) = selectedTitle Then
                lines(i) = editedLine
                Exit For
            End If
        End If
    Next i

    ' Write back to file
    fileNum = FreeFile
    Open App.Path & "\" & currentFile For Output As #fileNum
    For i = 0 To count - 1
        Print #fileNum, lines(i)
    Next i
    Close #fileNum

    MsgBox "Reader edited successfully!"
    readersEdited = readersEdited + 1

    ' Refresh lists and clear fields
    LoadCSVList currentFile
    LoadReadersList currentFile
    ClearReaderFields
    
End Sub

Private Sub ClearReaderFields()
    txtName.Text = ""
    txtSurname.Text = ""
    txtClass.Text = ""
    txtGrade.Text = ""
    cboReaders.ListIndex = -1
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

Private Function RemoveQuotes(TextVal As String) As String
    Dim temp As String
    temp = TextVal
    If Left(temp, 1) = """" And Right(temp, 1) = """" Then
        temp = Mid(temp, 2, Len(temp) - 2)
    End If
    temp = Replace(temp, """""", """")
    RemoveQuotes = temp
End Function

