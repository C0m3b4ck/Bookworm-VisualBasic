Attribute VB_Name = "worklog_management"
'functions for logging
Public booksAdded As Integer
Public booksEdited As Integer
Public booksRemoved As Integer

Public readersAdded As Integer
Public readersEdited As Integer
Public readersRemoved As Integer

Public loansAdded As Integer
Public loansEdited As Integer
Public loansRemoved As Integer

Public timeStart As String
Public timeEnd As String

Public majorOperations As Integer
Public dbsAdded, dbsEdited, dbsRemoved, backups As Integer

Public saveWorklogs As String
Public enableNetworking As String
Public enableSameIDs As String
Public checkLoans As String

Public currentUsername As String

Public LanguageFiles As New Collection

Public Function GetTimestamp() As String
    GetTimestamp = Format(Now, "yyyy-mm-dd hh:nn:ss")
End Function

Public Sub MakeWorklog(class As Integer)
If saveWorklogs = "True" Or saveWorklogs = "" Then
    If class = 3 Then
        'create log file
        Dim worklog As String
        worklog = "worklog_" & Format(Now, "yyyymmdd_hhnnss")
        timeEnd = GetTimestamp()
        CreateTextFile (worklog)
        
        'sum up major operations
        majorOperations = backups + dbsAdded + dbsEdited + dbsRemoved
        
        'write variables to log file
        WriteLineToFile worklog, ("Current user: " & currentUsername & vbNewLine & _
        "Time start: " & timeStart & _
        vbNewLine & "Time end:   " & timeEnd & _
        vbNewLine & "Major operations: " & majorOperations & _
        vbNewLine & "Databases added: " & dbsAdded & _
        vbNewLine & "Databases edited: " & dbsEdited & _
        vbNewLine & "Databases removed: " & dbsRemoved & _
        vbNewLine & "Backups made: " & backups & _
        vbNewLine & "Books added: " & booksAdded & _
        vbNewLine & "Books edited: " & booksEdited & _
        vbNewLine & "Books removed: " & booksRemoved & _
        vbNewLine & "Readers added: " & readersAdded & _
        vbNewLine & "Readers edited: " & readersEdited & _
        vbNewLine & "Readers removed: " & readersRemoved & _
        vbNewLine & "Loans removed: " & loansRemoved & _
        vbNewLine & "Loans added: " & loansAdded & _
        vbNewLine & "Loans edited: " & loansEdited)
        
        
        'clear all variables
        booksAdded = 0
        booksEdited = 0
        booksRemoved = 0
        loansAdded = 0
        loansEdited = 0
        loansRemoved = 0
        readersAdded = 0
        readersEdited = 0
        readersRemoved = 0
        majorOperations = 0
        dbsAdded = 0
        dbsRemoved = 0
        dbsEdited = 0
        backups = 0
        
        'check if language folder exists
        Dim worklog_path As String
        worklog_path = App.Path & "\worklogs\"
        
        If Dir(worklog_path, vbDirectory) = "" Then
            If doDebug = True Then MsgBox "Worklog folder not found! Creating folder at:" & vbNewLine & worklog_path, vbInformation
            MkDir worklog_path
        End If
        
        'move to \worklogs\ folder
            Dim worklog_file As String
            worklog_file = App.Path & "\" & worklog & ".txt"
            FileCopy worklog_file, worklog_path & Dir(worklog_file)
            Kill worklog_file
            If doDebug = True Then MsgBox "Worklog made: " & worklog_file, vbInformation

    ElseIf class = 2 Then
        'create log file
        worklog = "worklog_" & Format(Now, "yyyymmdd_hhnnss") 'ALSO USERID
        timeEnd = GetTimestamp()
        CreateTextFile (worklog)
        
        'write variables to log file
        'ALSO USERID
        WriteLineToFile worklog, ("Time start: " & timeStart & _
        vbNewLine & "Time end:   " & timeEnd & _
        vbNewLine & "Backups made: " & backups & _
        vbNewLine & "Books added: " & booksAdded & _
        vbNewLine & "Books edited: " & booksEdited & _
        vbNewLine & "Books removed: " & booksRemoved & _
        vbNewLine & "Readers added: " & readersAdded & _
        vbNewLine & "Readers edited: " & readersEdited & _
        vbNewLine & "Readers removed: " & readersRemoved & _
        vbNewLine & "Loans removed: " & loansRemoved & _
        vbNewLine & "Loans added: " & loansAdded & _
        vbNewLine & "Loans edited: " & loansEdited)
        
        
        'clear all variables
        booksAdded = 0
        booksEdited = 0
        booksRemoved = 0
        loansAdded = 0
        loansEdited = 0
        loansRemoved = 0
        readersAdded = 0
        readersEdited = 0
        readersRemoved = 0
        backups = 0
        
        'check if language folder exists
        worklog_path = App.Path & "\worklogs\"
        
        If Dir(worklog_path, vbDirectory) = "" Then
            If doDebug = True Then MsgBox "Worklog folder not found! Creating folder at:" & vbNewLine & worklog_path, vbInformation
            MkDir worklog_path
        End If
        
        'move to \worklogs\ folder
            worklog_file = App.Path & "\" & worklog & ".txt"
            FileCopy worklog_file, worklog_path & Dir(worklog_file)
            Kill worklog_file
            MsgBox "Worklog made: " & worklog_file, vbInformation
            
    ElseIf class = 1 Then
        'create log file
        worklog = "worklog_" & Format(Now, "yyyymmdd_hhnnss") 'ALSO USERID
        timeEnd = GetTimestamp()
        CreateTextFile (worklog)
        
        'sum up major operations
        majorOperations = backups + dbsAdded + dbsEdited + dbsRemoved
        
        'write variables to log file
        'ALSO USERID
        WriteLineToFile worklog, ("Time start: " & timeStart & _
        vbNewLine & "Time end:   " & timeEnd & _
        vbNewLine & "Loans removed: " & loansRemoved & _
        vbNewLine & "Loans added: " & loansAdded & _
        vbNewLine & "Loans edited: " & loansEdited)
        
        'clear all variables
        loansAdded = 0
        loansEdited = 0
        loansRemoved = 0
        
        'check if language folder exists
        worklog_path = App.Path & "\worklogs\"
        
        If Dir(worklog_path, vbDirectory) = "" Then
            If doDebug = True Then MsgBox "Worklog folder not found! Creating folder at:" & vbNewLine & worklog_path, vbInformation
            MkDir worklog_path
        End If
        
        'move to \worklogs\ folder
            worklog_file = App.Path & "\" & worklog & ".txt"
            FileCopy worklog_file, worklog_path & Dir(worklog_file)
            Kill worklog_file
            If doDebug = True Then MsgBox "Worklog made: " & worklog_file, vbInformation
            
    End If
End If

End Sub
