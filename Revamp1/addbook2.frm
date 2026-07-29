VERSION 5.00
Begin VB.Form superadmin_manage_books 
   BackColor       =   &H8000000D&
   Caption         =   "Add Book"
   ClientHeight    =   7785
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   8940
   LinkTopic       =   "Form10"
   ScaleHeight     =   7785
   ScaleWidth      =   8940
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdCheckID 
      Caption         =   "Check ID"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   7080
      TabIndex        =   29
      Top             =   1800
      Width           =   1335
   End
   Begin VB.CommandButton cmdBack2 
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
      Height          =   615
      Left            =   0
      TabIndex        =   26
      Top             =   7080
      Width           =   2415
   End
   Begin VB.ComboBox cboStatus 
      Height          =   315
      Left            =   2400
      TabIndex        =   25
      Text            =   "Status List"
      Top             =   2880
      Width           =   6015
   End
   Begin VB.ComboBox cboCategory 
      Height          =   315
      Left            =   2400
      TabIndex        =   24
      Text            =   "Category List"
      Top             =   2400
      Width           =   6015
   End
   Begin VB.CommandButton cmdRemovecategory 
      Caption         =   "Remove Category"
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
      TabIndex        =   23
      Top             =   4080
      Width           =   2775
   End
   Begin VB.CommandButton cmdEditcategory 
      Caption         =   "Edit Category"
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
      Left            =   3000
      TabIndex        =   22
      Top             =   4080
      Width           =   2895
   End
   Begin VB.CommandButton cmdAddcategory 
      Caption         =   "Add Category"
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
      Left            =   6000
      TabIndex        =   21
      Top             =   4080
      Width           =   2895
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "Edit Book"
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
      Left            =   5760
      TabIndex        =   20
      Top             =   7080
      Width           =   3015
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "Delete Book"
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
      Left            =   2520
      TabIndex        =   19
      Top             =   7080
      Width           =   3135
   End
   Begin VB.ComboBox cboBooks 
      Height          =   315
      Left            =   2880
      TabIndex        =   16
      Top             =   6600
      Width           =   5415
   End
   Begin VB.ListBox listBooks 
      Height          =   450
      Left            =   2880
      TabIndex        =   15
      Top             =   6000
      Width           =   5415
   End
   Begin VB.TextBox txtSearch 
      Height          =   495
      Left            =   2880
      TabIndex        =   13
      Top             =   4920
      Width           =   5415
   End
   Begin VB.ComboBox cboDB 
      Height          =   315
      Left            =   2880
      TabIndex        =   12
      Text            =   "Database List"
      Top             =   5520
      Width           =   5415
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
      Height          =   615
      Left            =   120
      TabIndex        =   11
      Top             =   3360
      Width           =   2535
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
      Height          =   615
      Left            =   2760
      TabIndex        =   10
      Top             =   3360
      Width           =   3255
   End
   Begin VB.CommandButton cmdSubmit 
      Caption         =   "Add Book"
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
      Left            =   6120
      TabIndex        =   9
      Top             =   3360
      Width           =   2775
   End
   Begin VB.TextBox txtID 
      Height          =   495
      Left            =   2400
      TabIndex        =   8
      Top             =   1800
      Width           =   4575
   End
   Begin VB.TextBox txtAuthor 
      Height          =   495
      Left            =   2400
      TabIndex        =   7
      Top             =   1200
      Width           =   6015
   End
   Begin VB.TextBox txtTitle 
      Height          =   495
      Left            =   2400
      TabIndex        =   6
      Top             =   600
      Width           =   6015
   End
   Begin VB.Label lblFocus 
      BackColor       =   &H8000000D&
      Height          =   495
      Left            =   0
      TabIndex        =   28
      Top             =   0
      Width           =   2415
   End
   Begin VB.Label Label10 
      BackColor       =   &H8000000D&
      Caption         =   "Select Book to Edit:"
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
      TabIndex        =   27
      Top             =   6600
      Width           =   2775
   End
   Begin VB.Label Label9 
      BackColor       =   &H8000000D&
      Caption         =   "Book Lists:"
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
      Left            =   1200
      TabIndex        =   18
      Top             =   6000
      Width           =   1575
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Caption         =   "Databases:"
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
      Left            =   1080
      TabIndex        =   17
      Top             =   5520
      Width           =   1695
   End
   Begin VB.Label Label7 
      BackColor       =   &H8000000D&
      Caption         =   "Search:"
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
      Left            =   1440
      TabIndex        =   14
      Top             =   4920
      Width           =   1335
   End
   Begin VB.Label Label6 
      BackColor       =   &H8000000D&
      Caption         =   "Status:"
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
      TabIndex        =   5
      Top             =   2880
      Width           =   2175
   End
   Begin VB.Label Label5 
      BackColor       =   &H8000000D&
      Caption         =   "Category:"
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
      Left            =   480
      TabIndex        =   4
      Top             =   2280
      Width           =   2175
   End
   Begin VB.Label Label4 
      BackColor       =   &H8000000D&
      Caption         =   "ID:"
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
      TabIndex        =   3
      Top             =   1680
      Width           =   615
   End
   Begin VB.Label Label3 
      BackColor       =   &H8000000D&
      Caption         =   "Author:"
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
      Left            =   480
      TabIndex        =   2
      Top             =   1080
      Width           =   1335
   End
   Begin VB.Label Label2 
      BackColor       =   &H8000000D&
      Caption         =   "Title:"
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
      TabIndex        =   1
      Top             =   600
      Width           =   975
   End
   Begin VB.Label Label1 
      BackColor       =   &H8000000D&
      Caption         =   "Manage Books"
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
      Left            =   3120
      TabIndex        =   0
      Top             =   0
      Width           =   3615
   End
End
Attribute VB_Name = "superadmin_manage_books"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private csvFiles() As String
Private currentFile As String
Private categories() As String
Private Const categoriesFile As String = "categories.csv"
Private allowedStatuses As Variant

Private Sub cmdCheckID_Click()
' Check for duplicate ID
    If Trim(txtID.Text) <> "" Then
        Dim fileNumCheck As Integer
        Dim lineCheck As String
        Dim fields() As String
        Dim idExists As Boolean
        idExists = False
        
        fileNumCheck = FreeFile
        Open App.Path & "\" & currentFile For Input As #fileNumCheck
        
        Do While Not EOF(fileNumCheck)
            Line Input #fileNumCheck, lineCheck
            If lineCheck <> "" Then
                fields = Split(lineCheck, ",")
                If UBound(fields) >= 2 Then
                    If Trim(TrimField(fields(2))) = Trim(txtID.Text) Then
                        idExists = True
                        Close #fileNumCheck
                        Exit Do
                    End If
                End If
            End If
        Loop
        
        Close #fileNumCheck
        
            If idExists Then
                MsgBox ("A book with ID '" & txtID.Text & "' already exists in the database. ")
            Else
                MsgBox "ID does not exist!"
            End If
    End If
End Sub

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
    txtTitle = ""
    txtAuthor = ""
    txtID = ""
End Sub

Public Sub Init()
    Me.Show
    
    Dim fileName As String
    Dim i As Integer
    Dim dbFound As Boolean
    Dim firstBooksFile As String
    Dim hasBooksInFirstLine As Boolean

    allowedStatuses = Array("borrowed", "lost", "available", "removed from library", "not for lending", "prolonged")

    ' List all csv files in the directory
    fileName = Dir(App.Path & "\*.csv")
    i = 0
    Do While fileName <> ""
        ReDim Preserve csvFiles(i)
        csvFiles(i) = fileName
        i = i + 1
        fileName = Dir()
    Loop

    ' Check for CSV database files other than users.csv and categories.csv
    dbFound = False
    firstBooksFile = ""

If i = 0 Then
    If userStatus = 3 Then
        MsgBox "No DB Found! Please create DB!", vbExclamation, "No DB Found!"
        superadmin_createdb.Init
        superadmin_createdb.SetFocus
    Else
        MsgBox "No DB Found! Request DB from Superadmin!", vbExclamation, "No DB Found!"
    End If
Else
    If UBound(csvFiles) >= 0 Then
        For i = 0 To UBound(csvFiles)
            If LCase(csvFiles(i)) <> "users.csv" And LCase(csvFiles(i)) <> LCase(categoriesFile) Then
                dbFound = True
                ' Check first human-readable (non-empty, non-blank) line for "books"
                If firstBooksFile = "" Then
                    If CsvFileHasBooksInFirstLine(csvFiles(i)) Then
                        firstBooksFile = csvFiles(i)
                    End If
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

    ' If found a CSV with "books" in first line, select it by default and inform user
    If firstBooksFile <> "" Then
        cboDB.Text = firstBooksFile
        currentFile = firstBooksFile
        MsgBox "Database '" & firstBooksFile & "' selected automatically (contains 'books' in first line).", vbInformation
    Else
        ' Select first listed CSV anyway
        If cboDB.ListCount > 0 Then
            cboDB.ListIndex = 0
            currentFile = cboDB.Text
        Else
            currentFile = ""
        End If
    End If

    ' Load categories from file
    LoadCategories

    ' Populate cboStatus with allowed statuses
    cboStatus.Clear
    Dim status As Variant
    For Each status In allowedStatuses
        cboStatus.AddItem status
    Next status

    ' Populate cboCategory with categories loaded
    PopulateCategoryCombo

    ' Load CSV list and book list from the selected file if any
    If currentFile <> "" Then
        LoadCSVList currentFile
        LoadBooksList currentFile
    End If
End Sub

Private Function CsvFileHasBooksInFirstLine(fileName As String) As Boolean
    Dim fileNum As Integer
    Dim line As String
    Dim firstLine As String

    CsvFileHasBooksInFirstLine = False
    If Len(Dir(App.Path & "\" & fileName)) = 0 Then Exit Function

    fileNum = FreeFile
    Open App.Path & "\" & fileName For Input As #fileNum
    Do While Not EOF(fileNum)
        Line Input #fileNum, line
        If Trim(line) <> "" Then
            firstLine = LCase(line)
            Exit Do
        End If
    Loop
    Close #fileNum

    If InStr(firstLine, "books") > 0 Then
        CsvFileHasBooksInFirstLine = True
    End If
End Function

Private Sub cboDB_Change()
    Dim selectedFile As String
    If cboDB.ListIndex = -1 Then Exit Sub

    selectedFile = cboDB.Text
    If Not CsvFileHasBooksInFirstLine(selectedFile) Then
        MsgBox "Warning: The selected database '" & selectedFile & "' does not contain 'books' in the first human-readable line.", vbExclamation, "Database Warning"
    End If

    currentFile = selectedFile
    LoadCSVList currentFile
    LoadBooksList currentFile
End Sub

Private Sub PopulateCategoryCombo()
    cboCategory.Clear
    Dim i As Integer
    ' checks if categories empty (done to avoid the Ubound error 9 when all categories are removed)
    If UBound(categories) > 0 Then
        For i = 0 To UBound(categories)
            cboCategory.AddItem categories(i)
        Next i
    Else
        MsgBox "Please create categories as they are required!", vbExclamation
    End If
End Sub

Private Sub LoadCategories()
    Dim fileNum As Integer
    Dim line As String
    Dim count As Long

    If Len(Dir(App.Path & "\" & categoriesFile)) = 0 Then
        ' Create default categories file with initial categories
        Dim fnum As Integer
        fnum = FreeFile
        Open App.Path & "\" & categoriesFile For Output As #fnum
        Print #fnum, "Fiction"
        Print #fnum, "Non-fiction"
        Print #fnum, "Science"
        Print #fnum, "History"
        Close #fnum
    End If

    fileNum = FreeFile
    Open App.Path & "\" & categoriesFile For Input As #fileNum
    count = 0
    Do While Not EOF(fileNum)
        Line Input #fileNum, line
        ReDim Preserve categories(count)
        categories(count) = line
        count = count + 1
    Loop
    Close #fileNum
End Sub

Private Sub SaveCategories()
    Dim fileNum As Integer
    Dim i As Integer
    fileNum = FreeFile
    Open App.Path & "\" & categoriesFile For Output As #fileNum
    For i = 0 To UBound(categories)
        Print #fileNum, categories(i)
    Next i
    Close #fileNum
End Sub

Private Sub cmdAddcategory_Click()
    Dim newCat As String
    newCat = InputBox("Enter new category name:", "Add Category")
    If Trim(newCat) = "" Then
        MsgBox "Category name cannot be empty.", vbExclamation
        Exit Sub
    End If

    Dim i As Integer
    For i = 0 To UBound(categories)
        If LCase(categories(i)) = LCase(newCat) Then
            MsgBox "Category already exists.", vbExclamation
            Exit Sub
        End If
    Next i

    ReDim Preserve categories(UBound(categories) + 1)
    categories(UBound(categories)) = newCat
    SaveCategories
    PopulateCategoryCombo
    MsgBox "Category added successfully."
End Sub

Private Sub cmdDelete_Click()
MsgBox "Delete function missing...somehow?!", vbExclamation
booksRemoved = booksRemoved + 1
End Sub

Private Sub cmdEditcategory_Click()
    Dim currentCat As String
    Dim newCat As String
    Dim i As Integer
    currentCat = InputBox("Enter current category name to rename:", "Rename Category")
    If Trim(currentCat) = "" Then Exit Sub
    newCat = InputBox("Enter new category name for '" & currentCat & "':", "Rename Category")
    If Trim(newCat) = "" Then
        MsgBox "New category name cannot be empty.", vbExclamation
        Exit Sub
    End If
    Dim found As Boolean
    found = False
    For i = 0 To UBound(categories)
        If LCase(categories(i)) = LCase(currentCat) Then
            Dim j As Integer
            For j = 0 To UBound(categories)
                If LCase(categories(j)) = LCase(newCat) Then
                    MsgBox "New category name already exists.", vbExclamation
                    Exit Sub
                End If
            Next j
            categories(i) = newCat
            found = True
            Exit For
        End If
    Next i
    If Not found Then
        MsgBox "Category not found.", vbExclamation
        Exit Sub
    End If
    SaveCategories
    PopulateCategoryCombo
    MsgBox "Category renamed successfully."
End Sub

Private Sub cmdRemovecategory_Click()
    Dim remCat As String
    remCat = InputBox("Enter category name to remove:", "Remove Category")
    If Trim(remCat) = "" Then Exit Sub
    Dim i As Integer
    Dim newCount As Integer
    Dim newCats() As String
    newCount = -1
    Dim found As Boolean
    found = False

    For i = 0 To UBound(categories)
        If LCase(categories(i)) = LCase(remCat) Then
            found = True
        Else
            newCount = newCount + 1
            ReDim Preserve newCats(newCount)
            newCats(newCount) = categories(i)
        End If
    Next i

    If Not found Then
        MsgBox "Category not found.", vbExclamation
        Exit Sub
    End If

    categories = newCats
    SaveCategories
    PopulateCategoryCombo
    MsgBox "Category removed successfully."
End Sub

Private Function IsValidStatus(status As String) As Boolean
    Dim i As Integer
    For i = LBound(allowedStatuses) To UBound(allowedStatuses)
        If LCase(status) = allowedStatuses(i) Then
            IsValidStatus = True
            Exit Function
        End If
    Next i
    IsValidStatus = False
End Function

Private Sub cmdSubmit_Click()
    If currentFile = "" Then
        MsgBox "Please select a database file."
        Exit Sub
    End If

    If Trim(txtTitle.Text) = "" Or Trim(txtAuthor.Text) = "" Then
        MsgBox "Title and Author are required."
        Exit Sub
    End If
    
    If txtID.Text = "" Then
        MsgBox "ID is required."
        Exit Sub
    End If

    If cboStatus.ListIndex = -1 Then
        MsgBox "Please select a valid status."
        Exit Sub
    End If

    If cboCategory.ListIndex = -1 Then
        MsgBox "Please select a valid category."
        Exit Sub
    End If

    Dim st As String
    st = LCase(cboStatus.Text)
    If Not IsValidStatus(st) Then
        MsgBox "Invalid status selected."
        Exit Sub
    End If

    Dim catExists As Boolean
    Dim i As Integer
    catExists = False
    For i = 0 To UBound(categories)
        If LCase(categories(i)) = LCase(cboCategory.Text) Then
            catExists = True
            Exit For
        End If
    Next i
    If Not catExists Then
        MsgBox "Category does not exist. Please add category before using it."
        Exit Sub
    End If
    
    ' Check for duplicate ID
    If Trim(txtID.Text) <> "" Then
        Dim fileNumCheck As Integer
        Dim lineCheck As String
        Dim fields() As String
        Dim idExists As Boolean
        idExists = False
        
        fileNumCheck = FreeFile
        Open App.Path & "\" & currentFile For Input As #fileNumCheck
        
        Do While Not EOF(fileNumCheck)
            Line Input #fileNumCheck, lineCheck
            If lineCheck <> "" Then
                fields = Split(lineCheck, ",")
                If UBound(fields) >= 2 Then
                    If Trim(TrimField(fields(2))) = Trim(txtID.Text) Then
                        idExists = True
                        Close #fileNumCheck
                        Exit Do
                    End If
                End If
            End If
        Loop
        
        Close #fileNumCheck
        
        If enableSameIDs = "False" Then
            If idExists Then
                Dim response As Integer
                response = MsgBox("A book with ID '" & txtID.Text & "' already exists in the database. Do you want to add this book anyway?", vbYesNo + vbQuestion, "Duplicate ID Found")
                If response = vbNo Then
                    Exit Sub
                End If
            End If
        End If
    End If

    Dim line As String
    line = EscapeCSV(txtTitle.Text) & "," & EscapeCSV(txtAuthor.Text) & "," & EscapeCSV(txtID.Text) & "," & _
           EscapeCSV(cboCategory.Text) & "," & EscapeCSV(cboStatus.Text)

    Dim fileNum As Integer
    fileNum = FreeFile
    Open App.Path & "\" & currentFile For Append As #fileNum
    Print #fileNum, line
    Close #fileNum

    MsgBox "Book added successfully."
    booksAdded = booksAdded + 1
    ' LoadLastBookData currentFile  Load last book data with ID cleared here - removed due to causing errors

    LoadCSVList currentFile
    LoadBooksList currentFile
    
    txtID.Text = ""
End Sub



'Private Sub cboBooks_Click() ' or call this from a "Load Book" button
'    If cboBooks.ListIndex = -1 Then Exit Sub
'
'    Dim fileNum As Integer
'    Dim line As String
'    Dim parts() As String
'    Dim selectedTitle As String
'
'    selectedTitle = cboBooks.Text
'    fileNum = FreeFile
'
'    Open App.Path & "\" & currentFile For Input As #fileNum
'    Do While Not EOF(fileNum)
'        Line Input #fileNum, line
'        parts = Split(line, ",")
'        If UBound(parts) >= 0 Then
'            If RemoveQuotes(Trim(parts(0))) = selectedTitle Then
                ' Load all fields from the selected book
'                txtTitle.Text = RemoveQuotes(Trim(parts(0)))
'               txtAuthor.Text = RemoveQuotes(Trim(parts(1)))
'                txtID.Text = RemoveQuotes(Trim(parts(2)))
'
                ' Set category combo
 '               Dim catIndex As Integer
  '              catIndex = FindComboIndex(cboCategory, Trim(parts(3)))
   '             If catIndex >= 0 Then cboCategory.ListIndex = catIndex
                
                ' Set status combo
    '            Dim statusIndex As Integer
     '           statusIndex = FindComboIndex(cboStatus, Trim(parts(4)))
      '          If statusIndex >= 0 Then cboStatus.ListIndex = statusIndex
       '
        '        Close #fileNum
         '       Exit Sub
        '    End If
    '    End If
 '   Loop
   ' Close #fileNum
' End Sub

Private Function FindComboIndex(cbo As ComboBox, searchText As String) As Integer
    Dim i As Integer
    For i = 0 To cbo.ListCount - 1
        If LCase(Trim(cbo.List(i))) = LCase(Trim(searchText)) Then
            FindComboIndex = i
            Exit Function
        End If
    Next i
    FindComboIndex = -1
End Function

Private Sub cmdEdit_Click()
    If cboBooks.ListIndex = -1 Then
        MsgBox "Please select a book to edit."
        Exit Sub
    End If

    If Trim(txtTitle.Text) = "" Or Trim(txtAuthor.Text) = "" Then
        MsgBox "Title and Author are required."
        Exit Sub
    End If

    If cboStatus.ListIndex = -1 Then
        MsgBox "Please select a valid status."
        Exit Sub
    End If

    If cboCategory.ListIndex = -1 Then
        MsgBox "Please select a valid category."
        Exit Sub
    End If

    ' Validate status
    Dim st As String
    st = LCase(cboStatus.Text)
    If Not IsValidStatus(st) Then
        MsgBox "Invalid status selected."
        Exit Sub
    End If

    ' Validate category exists
    Dim catExists As Boolean
    Dim j As Integer
    catExists = False
    For j = 0 To UBound(categories)
        If LCase(categories(j)) = LCase(cboCategory.Text) Then
            catExists = True
            Exit For
        End If
    Next j
    If Not catExists Then
        MsgBox "Category does not exist. Please add category before using it."
        Exit Sub
    End If

    Dim fileNum As Integer
    Dim lines() As String
    Dim line As String
    Dim count As Long
    Dim i As Long
    Dim selectedTitle As String
    
    selectedTitle = cboBooks.Text
    Dim editedLine As String
    editedLine = EscapeCSV(txtTitle.Text) & "," & EscapeCSV(txtAuthor.Text) & "," & _
                 EscapeCSV(txtID.Text) & "," & EscapeCSV(cboCategory.Text) & "," & EscapeCSV(cboStatus.Text)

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

    ' Find and replace the matching book line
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

    MsgBox "Book edited successfully!"
    booksEdited = booksEdited + 1

    ' Refresh lists and clear fields
    LoadCSVList currentFile
    LoadBooksList currentFile
    ClearBookFields
End Sub

Private Sub txtSearch_Change()
    FilterCSVList currentFile, txtSearch.Text
End Sub

Private Sub LoadLastBookData(fileName As String)
    Dim fileNum As Integer
    Dim lines() As String
    Dim line As String
    Dim count As Long
    Dim parts() As String
    
    If Len(Dir(App.Path & "\" & fileName)) = 0 Then Exit Sub
    
    fileNum = FreeFile
    Open App.Path & "\" & fileName For Input As #fileNum
    count = 0
    Do While Not EOF(fileNum)
        Line Input #fileNum, line
        If Trim(line) <> "" Then
            ReDim Preserve lines(count)
            lines(count) = line
            count = count + 1
        End If
    Loop
    Close #fileNum
    
    If count = 0 Then Exit Sub ' No entries
    
    ' Get last line
    parts = Split(lines(count - 1), ",")
    If UBound(parts) >= 0 Then
        txtTitle.Text = RemoveQuotes(parts(0))
        txtAuthor.Text = IIf(UBound(parts) >= 1, RemoveQuotes(parts(1)), "")
        txtID.Text = "" ' Clear ID field for new entry
        cboCategory.Text = IIf(UBound(parts) >= 3, RemoveQuotes(parts(3)), "")
        cboStatus.Text = IIf(UBound(parts) >= 4, RemoveQuotes(parts(4)), "")
    End If
End Sub


Private Sub LoadCSVList(fileName As String)
    Dim fileNum As Integer
    Dim line As String
    Dim lines() As String
    Dim count As Long
    Dim parts() As String

    listBooks.Clear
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
        parts = Split(lines(i), ",")
        If UBound(parts) >= 0 Then
            listBooks.AddItem RemoveQuotes(parts(0)) ' Add only book title to list
        End If
    Next i
End Sub

Private Sub FilterCSVList(fileName As String, keyword As String)
    Dim fileNum As Integer
    Dim line As String
    Dim parts() As String

    listBooks.Clear
    If Len(Dir(App.Path & "\" & fileName)) = 0 Then Exit Sub

    If keyword = "" Then
        LoadCSVList fileName
        Exit Sub
    End If

    fileNum = FreeFile
    Open App.Path & "\" & fileName For Input As #fileNum
    Do While Not EOF(fileNum)
        Line Input #fileNum, line
        parts = Split(line, ",")
        If UBound(parts) >= 0 Then
            If InStr(1, RemoveQuotes(parts(0)), keyword, vbTextCompare) > 0 Then
                listBooks.AddItem RemoveQuotes(parts(0)) ' Add filtered book titles only
            End If
        End If
    Loop
    Close #fileNum
End Sub

Private Sub LoadBooksList(fileName As String)
    Dim fileNum As Integer
    Dim line As String
    Dim parts() As String

    cboBooks.Clear
    If Len(Dir(App.Path & "\" & fileName)) = 0 Then Exit Sub

    fileNum = FreeFile
    Open App.Path & "\" & fileName For Input As #fileNum
    Do While Not EOF(fileNum)
        Line Input #fileNum, line
        parts = Split(line, ",")
        If UBound(parts) >= 0 Then
            cboBooks.AddItem RemoveQuotes(parts(0)) ' Add title for selection
        End If
    Loop
    Close #fileNum
End Sub

Private Sub cboBooks_Click()
    Dim fileNum As Integer
    Dim line As String
    Dim parts() As String

    If cboBooks.ListIndex = -1 Then Exit Sub

    fileNum = FreeFile
    Open App.Path & "\" & currentFile For Input As #fileNum
    Do While Not EOF(fileNum)
        Line Input #fileNum, line
        parts = Split(line, ",")
        If UBound(parts) >= 0 Then
            If RemoveQuotes(parts(0)) = cboBooks.Text Then
                txtTitle.Text = RemoveQuotes(parts(0))
                txtAuthor.Text = IIf(UBound(parts) >= 1, RemoveQuotes(parts(1)), "")
                txtID.Text = IIf(UBound(parts) >= 2, RemoveQuotes(parts(2)), "")
                cboCategory.Text = IIf(UBound(parts) >= 3, RemoveQuotes(parts(3)), "")
                cboStatus.Text = IIf(UBound(parts) >= 4, RemoveQuotes(parts(4)), "")
                Exit Do
            End If
        End If
    Loop
    Close #fileNum
End Sub

Private Sub ClearBookFields()
    txtTitle.Text = ""
    txtAuthor.Text = ""
    txtID.Text = ""
    cboCategory.Text = ""
    cboStatus.Text = ""
    cboBooks.ListIndex = -1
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


