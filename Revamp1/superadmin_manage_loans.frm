VERSION 5.00
Begin VB.Form superadmin_manage_loans 
   BackColor       =   &H8000000D&
   Caption         =   "Manage Loans"
   ClientHeight    =   8445
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5865
   LinkTopic       =   "Form10"
   ScaleHeight     =   8445
   ScaleWidth      =   5865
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
      Height          =   615
      Left            =   1200
      TabIndex        =   24
      Top             =   7680
      Width           =   3495
   End
   Begin VB.TextBox txtSearchLoans 
      Height          =   375
      Left            =   1800
      TabIndex        =   23
      Top             =   6360
      Width           =   3735
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Delete Loan"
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
      Left            =   0
      TabIndex        =   21
      Top             =   4920
      Width           =   1815
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "Edit Loan"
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
      Left            =   1920
      TabIndex        =   20
      Top             =   4920
      Width           =   1815
   End
   Begin VB.CommandButton cmdSubmit 
      Caption         =   "Add Loan"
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
      Left            =   3840
      TabIndex        =   19
      Top             =   4920
      Width           =   1935
   End
   Begin VB.ListBox listLoans 
      Height          =   645
      Left            =   240
      TabIndex        =   18
      Top             =   6840
      Width           =   5295
   End
   Begin VB.TextBox txtSearchUsers 
      Height          =   375
      Left            =   2520
      TabIndex        =   16
      Top             =   3000
      Width           =   3135
   End
   Begin VB.TextBox txtSearchBooks 
      Height          =   375
      Left            =   2280
      TabIndex        =   14
      Top             =   3960
      Width           =   3375
   End
   Begin VB.ComboBox cboBooks 
      Height          =   315
      Left            =   2280
      TabIndex        =   10
      Text            =   "Book Selection"
      Top             =   4440
      Width           =   3375
   End
   Begin VB.ComboBox cboReaders 
      Height          =   315
      Left            =   2280
      TabIndex        =   9
      Text            =   "Reader Selection"
      Top             =   3480
      Width           =   3375
   End
   Begin VB.ComboBox cboLoanDB 
      Height          =   315
      Left            =   2040
      TabIndex        =   4
      Text            =   "Loan Database"
      Top             =   2160
      Width           =   3615
   End
   Begin VB.ComboBox cboBooksDB 
      Height          =   315
      Left            =   2040
      TabIndex        =   3
      Text            =   "Book Database"
      Top             =   1680
      Width           =   3615
   End
   Begin VB.ComboBox cboReadersDB 
      Height          =   315
      Left            =   2040
      TabIndex        =   2
      Text            =   "Reader Database"
      Top             =   1200
      Width           =   3615
   End
   Begin VB.Label Label12 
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
      Height          =   375
      Left            =   240
      TabIndex        =   22
      Top             =   6360
      Width           =   1455
   End
   Begin VB.Label Label11 
      BackColor       =   &H8000000D&
      Caption         =   "Loans"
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
      Left            =   2280
      TabIndex        =   17
      Top             =   5880
      Width           =   1095
   End
   Begin VB.Label Label10 
      BackColor       =   &H8000000D&
      Caption         =   "Search Readers:"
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
      TabIndex        =   15
      Top             =   3000
      Width           =   2415
   End
   Begin VB.Label Label9 
      BackColor       =   &H8000000D&
      Caption         =   "Search Books:"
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
      TabIndex        =   13
      Top             =   3960
      Width           =   2175
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Caption         =   "Book:"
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
      Left            =   960
      TabIndex        =   12
      Top             =   4440
      Width           =   1095
   End
   Begin VB.Label Label7 
      BackColor       =   &H8000000D&
      Caption         =   "Reader:"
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
      Left            =   600
      TabIndex        =   11
      Top             =   3480
      Width           =   1455
   End
   Begin VB.Label Label6 
      BackColor       =   &H8000000D&
      Caption         =   "Select"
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
      Left            =   2400
      TabIndex        =   8
      Top             =   2520
      Width           =   1215
   End
   Begin VB.Label Label5 
      BackColor       =   &H8000000D&
      Caption         =   "Loans:"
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
      Left            =   720
      TabIndex        =   7
      Top             =   2040
      Width           =   1215
   End
   Begin VB.Label Label4 
      BackColor       =   &H8000000D&
      Caption         =   "Books:"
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
      TabIndex        =   6
      Top             =   1560
      Width           =   1215
   End
   Begin VB.Label Label3 
      BackColor       =   &H8000000D&
      Caption         =   "Readers:"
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
      Left            =   240
      TabIndex        =   5
      Top             =   1080
      Width           =   1695
   End
   Begin VB.Label Label2 
      BackColor       =   &H8000000D&
      Caption         =   "Databases"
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
      Left            =   2040
      TabIndex        =   1
      Top             =   600
      Width           =   1935
   End
   Begin VB.Label Label1 
      BackColor       =   &H8000000D&
      Caption         =   "Manage Loans"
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
      Left            =   1320
      TabIndex        =   0
      Top             =   0
      Width           =   3495
   End
End
Attribute VB_Name = "superadmin_manage_loans"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Private readersFiles() As String
Private booksFiles() As String
Private loanFiles() As String

Private currentReadersDB As String
Private currentBooksDB As String
Private currentLoanDB As String
Private csvFiles() As String

Private dbFound As Boolean
Private firstBooksFile As String
Dim tempResult As String

Private Sub cmdBack_Click()
If userStatus = 3 Then
    superadmin_menu.Show
    Me.Hide
ElseIf userStatus = 2 Then
    admin_menu.Show
    Me.Hide
ElseIf userStatus = 1 Then
    user_menu.Show
    Me.Hide
End If
End Sub

Public Sub Init()
    Me.Show
    Dim fileName As String
    Dim i As Integer
    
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
End If

    'scan .csv for correct dbs
    tempResult = GetCSVLineWithWord("book")
    MsgBox tempResult, vbOKOnly

    ' Populate DB selectors
    cboReadersDB.Clear
    cboBooksDB.Clear
    cboLoanDB.Clear
    For i = 0 To UBound(readersFiles)
        cboReadersDB.AddItem readersFiles(i)
        cboBooksDB.AddItem booksFiles(i)
        cboLoanDB.AddItem loanFiles(i)
    Next i

    If cboReadersDB.ListCount > 0 Then cboReadersDB.ListIndex = 0
    If cboBooksDB.ListCount > 0 Then cboBooksDB.ListIndex = 0
    If cboLoanDB.ListCount > 0 Then cboLoanDB.ListIndex = 0

    'load user selected dbs
    currentReadersDB = cboReadersDB.Text
    currentBooksDB = cboBooksDB.Text
    currentLoanDB = cboLoanDB.Text

    LoadReadersList currentReadersDB, ""
    LoadBooksList currentBooksDB, ""
    LoadLoanList currentLoanDB, ""
End Sub

Private Sub cboReadersDB_Click()
    currentReadersDB = cboReadersDB.Text
    txtSearchUsers.Text = ""
    LoadReadersList currentReadersDB, ""
End Sub

Private Sub cboBooksDB_Click()
    currentBooksDB = cboBooksDB.Text
    txtSearchBooks.Text = ""
    LoadBooksList currentBooksDB, ""
End Sub

Private Sub cboLoanDB_Click()
    currentLoanDB = cboLoanDB.Text
    txtSearchLoans.Text = ""
    LoadLoanList currentLoanDB, ""
End Sub

Private Sub txtSearchUsers_Change()
    LoadReadersList currentReadersDB, txtSearchUsers.Text
End Sub

Private Sub txtSearchBooks_Change()
    LoadBooksList currentBooksDB, txtSearchBooks.Text
End Sub

Private Sub txtSearchLoans_Change()
    LoadLoanList currentLoanDB, txtSearchLoans.Text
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

Private Sub LoadReadersList(fileName As String, Optional keyword As String = "")
    Dim fileNum As Integer
    Dim line As String
    Dim parts() As String
    cboReaders.Clear

    If Len(Dir(App.Path & "\" & fileName)) = 0 Then Exit Sub

    fileNum = FreeFile
    Open App.Path & "\" & fileName For Input As #fileNum
    Do While Not EOF(fileNum)
        Line Input #fileNum, line
        If keyword = "" Or InStr(1, line, keyword, vbTextCompare) > 0 Then
            parts = Split(line, ",")
            If UBound(parts) >= 1 Then
                cboReaders.AddItem RemoveQuotes(parts(0)) & " " & RemoveQuotes(parts(1))
            End If
        End If
    Loop
    Close #fileNum
End Sub

Private Sub LoadBooksList(fileName As String, Optional keyword As String = "")
    Dim fileNum As Integer
    Dim line As String
    Dim parts() As String
    cboBooks.Clear

    If Len(Dir(App.Path & "\" & fileName)) = 0 Then Exit Sub

    fileNum = FreeFile
    Open App.Path & "\" & fileName For Input As #fileNum
    Do While Not EOF(fileNum)
        Line Input #fileNum, line
        If keyword = "" Or InStr(1, line, keyword, vbTextCompare) > 0 Then
            parts = Split(line, ",")
            If UBound(parts) >= 0 Then
                cboBooks.AddItem RemoveQuotes(parts(0))
            End If
        End If
    Loop
    Close #fileNum
End Sub

Private Sub LoadLoanList(fileName As String, Optional keyword As String = "")
    Dim fileNum As Integer
    Dim line As String
    Dim lines() As String
    Dim count As Long

    listLoans.Clear
    If Len(Dir(App.Path & "\" & fileName)) = 0 Then Exit Sub

    fileNum = FreeFile
    Open App.Path & "\" & fileName For Input As #fileNum
    count = 0
    Do While Not EOF(fileNum)
        Line Input #fileNum, line
        If keyword = "" Or InStr(1, line, keyword, vbTextCompare) > 0 Then
            ReDim Preserve lines(count)
            lines(count) = line
            count = count + 1
        End If
    Loop
    Close #fileNum

    Dim i As Long
    For i = 0 To count - 1
        listLoans.AddItem lines(i)
    Next i
End Sub

Private Sub cmdSubmit_Click()
    Dim readerName As String
    Dim bookName As String
    Dim ts As String

    If cboReaders.ListIndex = -1 Then
        MsgBox "Please select a reader."
        Exit Sub
    End If

    If cboBooks.ListIndex = -1 Then
        MsgBox "Please select a book."
        Exit Sub
    End If

    If currentLoanDB = "" Then
        MsgBox "Please select a loan database."
        Exit Sub
    End If

    readerName = cboReaders.Text
    bookName = cboBooks.Text
    ts = Format$(Now, "yyyy-mm-dd HH:nn:ss")

    Dim line As String
    line = EscapeCSV(readerName) & "," & EscapeCSV(bookName) & "," & EscapeCSV(ts)

    Dim fileNum As Integer
    fileNum = FreeFile
    Open App.Path & "\" & currentLoanDB For Append As #fileNum
    Print #fileNum, line
    Close #fileNum

    MsgBox "Loan added successfully."

    LoadLoanList currentLoanDB, txtSearchLoans.Text
End Sub

Private Sub cmdDelete_Click()
    Dim lines() As String
    Dim fileNum As Integer
    Dim line As String
    Dim count As Long
    Dim i As Long
    Dim newLines() As String

    If listLoans.ListIndex = -1 Then
        MsgBox "Please select a loan to delete."
        Exit Sub
    End If

    If MsgBox("Are you sure you want to delete the selected loan?", vbYesNo + vbQuestion) = vbNo Then Exit Sub

    fileNum = FreeFile
    Open App.Path & "\" & currentLoanDB For Input As #fileNum
    count = 0
    Do While Not EOF(fileNum)
        Line Input #fileNum, line
        ReDim Preserve lines(count)
        lines(count) = line
        count = count + 1
    Loop
    Close #fileNum

    Dim selectedLoan As String
    selectedLoan = listLoans.List(listLoans.ListIndex)

    Dim newCount As Long
    newCount = 0

    For i = 0 To count - 1
        If lines(i) <> selectedLoan Then
            ReDim Preserve newLines(newCount)
            newLines(newCount) = lines(i)
            newCount = newCount + 1
        End If
    Next i

    fileNum = FreeFile
    Open App.Path & "\" & currentLoanDB For Output As #fileNum
    For i = 0 To newCount - 1
        Print #fileNum, newLines(i)
    Next i
    Close #fileNum

    MsgBox "Loan deleted successfully."
    LoadLoanList currentLoanDB, txtSearchLoans.Text
End Sub

Private Sub cmdEdit_Click()
    Dim lines() As String
    Dim fileNum As Integer
    Dim line As String
    Dim count As Long
    Dim i As Long

    If listLoans.ListIndex = -1 Then
        MsgBox "Please select a loan to edit."
        Exit Sub
    End If

    Dim readerName As String
    Dim bookName As String
    Dim ts As String
    Dim editedLine As String

    If cboReaders.ListIndex = -1 Or cboBooks.ListIndex = -1 Then
        MsgBox "Please select both reader and book."
        Exit Sub
    End If

    readerName = cboReaders.Text
    bookName = cboBooks.Text
    ts = Format$(Now, "yyyy-mm-dd HH:nn:ss")

    editedLine = EscapeCSV(readerName) & "," & EscapeCSV(bookName) & "," & EscapeCSV(ts)

    fileNum = FreeFile
    Open App.Path & "\" & currentLoanDB For Input As #fileNum
    count = 0
    Do While Not EOF(fileNum)
        Line Input #fileNum, line
        ReDim Preserve lines(count)
        lines(count) = line
        count = count + 1
    Loop
    Close #fileNum

    Dim oldLoan As String
    oldLoan = listLoans.List(listLoans.ListIndex)

    For i = 0 To count - 1
        If lines(i) = oldLoan Then
            lines(i) = editedLine
            Exit For
        End If
    Next i

    fileNum = FreeFile
    Open App.Path & "\" & currentLoanDB For Output As #fileNum
    For i = 0 To count - 1
        Print #fileNum, lines(i)
    Next i
    Close #fileNum

    MsgBox "Loan edited successfully."
    LoadLoanList currentLoanDB, txtSearchLoans.Text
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

