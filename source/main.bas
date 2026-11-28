Attribute VB_Name = "main"
Option Explicit

Public LanguageFiles As New Collection

Public userStatus As Integer
Public userID As String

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

Public isEnglish As Boolean
Public defaultLanguage As String
Public saveWorklogs As String
Public enableNetworking As String
Public enableSameIDs As String
Public checkLoans As String

Public currentUsername As String

Public Function IsFormLoaded(FormName As String) As Boolean
    Dim f As Form
    On Error Resume Next
    For Each f In Forms
        If f.name = FormName Then
            IsFormLoaded = True
            Exit Function
        End If
    Next
    IsFormLoaded = False
End Function

Public Function UnloadAllForms(class As Integer)
    If class = 3 Then
        Unload settings
        Unload superadmin_createdb
        Unload superadmin_database_help
        Unload superadmin_deletedb
        Unload superadmin_manage_books
        Unload superadmin_manage_databases
        Unload superadmin_manage_loans
        Unload superadmin_manage_readers
        Unload superadmin_manage_users
        Unload superadmin_panel
        Unload superadmin_add_users
        Unload superadmin_edit_users
    ElseIf class = 2 Then
        Unload backup
        Unload superadmin_manage_books
        Unload superadmin_manage_loans
        Unload superadmin_manage_readers
        Unload admin_panel
    ElseIf class = 1 Then
        Unload user_menu
        Unload superadmin_manage_loans
    End If
End Function

Public Function LoadAllForms(class As Integer)
    If class = 3 Then
        Load settings
        Load superadmin_createdb
        Load superadmin_database_help
        Load superadmin_deletedb
        Load superadmin_manage_books
        Load superadmin_manage_databases
        Load superadmin_manage_loans
        Load superadmin_manage_readers
        Load superadmin_manage_users
        Load superadmin_panel
        Load superadmin_add_users
        Load superadmin_edit_users
        superadmin_createdb.Hide
        superadmin_database_help.Hide
        superadmin_deletedb.Hide
        superadmin_manage_books.Hide
        superadmin_manage_databases.Hide
        superadmin_manage_loans.Hide
        superadmin_manage_readers.Hide
        superadmin_manage_users.Hide
        superadmin_panel.Hide
        superadmin_add_users.Hide
        superadmin_edit_users.Hide
        settings.Hide
    ElseIf class = 2 Then
        Load backup
        Load superadmin_manage_books
        Load superadmin_manage_loans
        Load superadmin_manage_readers
        Load admin_panel
        backup.Hide
        superadmin_manage_books.Hide
        superadmin_manage_loans.Hide
        superadmin_manage_readers.Hide
        admin_panel.Hide
    ElseIf class = 1 Then
        Load user_menu
        Load superadmin_manage_loans
        user_menu.Hide
        superadmin_manage_loans.Hide
    End If
End Function


Public Function GetCSVLineWithWord(sSearchWord As String) As String
    Dim sDir As String, sFile As String, sLine As String
    Dim fso As Object, ts As Object, folder As Object, file As Object
    
    GetCSVLineWithWord = ""
    
    ' DEBUG: Show where it's looking
    sDir = App.Path
    Debug.Print "Looking in: " & sDir  ' Check Immediate Window (Ctrl+G)
    
    Set fso = CreateObject("Scripting.FileSystemObject")
    
    ' DEBUG: List all files
    If fso.FolderExists(sDir) Then
        Set folder = fso.GetFolder(sDir)
        Debug.Print "Files found:"
        For Each file In folder.Files
            Debug.Print "  " & file.name
            If LCase(Right(file.name, 4)) = ".csv" Then
                Debug.Print "  *** CSV FOUND: " & file.name
            End If
        Next
    Else
        Debug.Print "Folder not found!"
        Exit Function
    End If
    
    ' Now search CSVs
    For Each file In folder.Files
        If LCase(Right(file.name, 4)) = ".csv" Then
            Debug.Print "Reading: " & file.Path
            Set ts = fso.OpenTextFile(file.Path, 1)
            
            Do While Not ts.AtEndOfStream
                sLine = Trim(ts.ReadLine)
                Debug.Print "Line: [" & sLine & "]"
                
                If InStr(1, sLine, sSearchWord, vbTextCompare) > 0 Then
                    Debug.Print "MATCH FOUND!"
                    GetCSVLineWithWord = sLine
                    ts.Close: Exit Function
                End If
            Loop
            ts.Close
        End If
    Next
End Function

Public Sub WriteChangelog()
    'create changelog file
    If Dir(App.Path & "\settings.txt") = "" Then
        MsgBox "Made changelog in current directory! Please read for any current information!", vbInformation
        Dim settingsPath As String
        settingsPath = App.Path & "\changelog.txt"
        CreateTextFile ("changelog")
        Call WriteLineToFile("changelog", "Changelog for BookwormVB 1.5.8, February 19, 2026" & vbNewLine & _
        "* removed all button underscores" & vbNewLine & _
        "* made some menus slimmer" & vbNewLine & _
        "* removed broken keybinds" & vbNewLine & _
        "* saves current user name to worklog, added it to welcome message" & vbNewLine)
        
    End If
End Sub

Public Sub WriteLineToFile(ByVal fileName As String, ByVal lineText As String)
    Dim FileNumber As Integer
    FileNumber = FreeFile
    Open App.Path & "\" & fileName & ".txt" For Output As #FileNumber
    Print #FileNumber, lineText
    Close #FileNumber
End Sub

Public Sub CreateTextFile(ByVal fileName As String)
    Dim FileNumber As Integer
    FileNumber = FreeFile
    Open App.Path & "\" & fileName & ".txt" For Output As #FileNumber
    Close #FileNumber
End Sub

Public Function GetTimestamp() As String
    GetTimestamp = Format(Now, "yyyy-mm-dd hh:nn:ss")
End Function

Public Sub LoadTextData(filePath As String)
    Dim fileNum As Integer
    Dim language As String, langName As String, fontRegion As String
    Dim lineText As String, parts() As String
    Dim textArr() As String, sizeArr() As Integer, boldArr() As Boolean
    Dim i As Long
    
    fileNum = FreeFile
    Open filePath For Input As #fileNum
    
    Line Input #fileNum, language    ' ALWAYS "language"
    Line Input #fileNum, langName    ' for example "english-us"
    Line Input #fileNum, fontRegion  ' "default" is "Western"
    
    i = -1  ' Array counter starts at 0
    While Not EOF(fileNum)
        Line Input #fileNum, lineText
        parts = Split(Trim(lineText), ",")
        If UBound(parts) >= 2 Then
            i = i + 1
            ReDim Preserve textArr(i)
            ReDim Preserve sizeArr(i)
            ReDim Preserve boldArr(i)
            
            textArr(i) = Trim(parts(0))      ' Text
            sizeArr(i) = CInt(Trim(parts(1))) ' Size
            boldArr(i) = CBool(Trim(parts(2))) ' Bold flag
        End If
    Wend
    Close #fileNum
    
    ' Arrays now populated - ready for use
End Sub

Public Sub FindTxtFilesWithWord(searchWord As String, lst As ListBox, searchPath As String)
    Dim fileName As String, firstLine As String, secondLine As String
    Dim fileNum As Integer, fullPath As String
    
    lst.Clear
    Set LanguageFiles = New Collection
    
    fileName = Dir(searchPath & "\*.txt")
    Do While fileName <> ""
        fullPath = searchPath & "\" & fileName
        fileNum = FreeFile
        Open fullPath For Input As #fileNum
        If Not EOF(fileNum) Then
            Line Input #fileNum, firstLine
            If Not EOF(fileNum) Then
                Line Input #fileNum, secondLine
                Close #fileNum
                If InStr(1, firstLine, searchWord, vbTextCompare) > 0 Then
                    lst.AddItem Trim(secondLine)  ' Shows "english-us", "spanish" etc.
                    LanguageFiles.Add fullPath     ' Stores full path
                End If
            End If
        End If
        fileName = Dir()
    Loop
End Sub


Public Function DoesFolderExist(FolderPath As String) As Boolean
    DoesFolderExist = (Dir(FolderPath, vbDirectory) <> "")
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
            MsgBox "Worklog folder not found! Creating folder at:" & vbNewLine & worklog_path, vbInformation
            MkDir worklog_path
        End If
        
        'move to \worklogs\ folder
            Dim worklog_file As String
            worklog_file = App.Path & "\" & worklog & ".txt"
            FileCopy worklog_file, worklog_path & Dir(worklog_file)
            Kill worklog_file
            MsgBox "Worklog made: " & worklog_file, vbInformation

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
            MsgBox "Worklog folder not found! Creating folder at:" & vbNewLine & worklog_path, vbInformation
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
            MsgBox "Worklog folder not found! Creating folder at:" & vbNewLine & worklog_path, vbInformation
            MkDir worklog_path
        End If
        
        'move to \worklogs\ folder
            worklog_file = App.Path & "\" & worklog & ".txt"
            FileCopy worklog_file, worklog_path & Dir(worklog_file)
            Kill worklog_file
            MsgBox "Worklog made: " & worklog_file, vbInformation
            
    End If
End If

End Sub

Public Sub SaveDefaultSettings(DoMsgBox As Boolean)
    Dim fileNum As Integer, filePath As String
    
    filePath = App.Path & "\settings.txt"
    fileNum = FreeFile
    
    On Error GoTo ErrorHandler
    
    ' Delete old file first
    If Dir(filePath) <> "" Then Kill filePath
    
    Open filePath For Output As #fileNum
    Print #fileNum, "English-US"
    Print #fileNum, "True"
    Print #fileNum, "False"
    Print #fileNum, "False"
    Print #fileNum, "True"
    Close #fileNum
    
    If DoMsgBox = True Then MsgBox "SAVED settings to: " & filePath  ' CONFIRM it worked
    Exit Sub
    
ErrorHandler:
    If DoMsgBox = True Then MsgBox "SAVE ERROR: " & Err.Description & vbCrLf & "Path: " & filePath
End Sub

Public Sub SaveSettings(DoMsgBox As Boolean)
    Dim fileNum As Integer, filePath As String
    
    filePath = App.Path & "\settings.txt"
    fileNum = FreeFile
    
    On Error GoTo ErrorHandler
    
    ' Delete old file first
    If Dir(filePath) <> "" Then Kill filePath
    
    Open filePath For Output As #fileNum
    Print #fileNum, defaultLanguage
    Print #fileNum, saveWorklogs
    Print #fileNum, enableNetworking
    Print #fileNum, enableSameIDs
    Print #fileNum, checkLoans
    Close #fileNum
    
    If DoMsgBox = True Then MsgBox "SAVED settings to: " & filePath  ' CONFIRM it worked
    Exit Sub
    
ErrorHandler:
    If DoMsgBox = True Then MsgBox "SAVE ERROR: " & Err.Description & vbCrLf & "Path: " & filePath
End Sub

Public Sub LoadSettings()
    Dim line As String
    Dim filePath As String
    filePath = App.Path & "\settings.txt"
    
    ' Read each line safely - missing lines auto-default
    defaultLanguage = ReadLine(filePath, 1)
    If defaultLanguage = "" Then defaultLanguage = "English-US"
    If defaultLanguage = "English-US" Then defaultLanguage = "English-US"
    
    saveWorklogs = ReadLine(filePath, 2)
    If saveWorklogs = "" Then saveWorklogs = "True"
    If saveWorklogs = "False" Then saveWorklogs = "False"
    
    'check networking
    line = ReadLine(filePath, 3)
    If line = "" Then enableNetworking = "False"
    If line = "True" Then enableNetworking = "True"
    If line = "False" Then enableNetworking = "False"
    
    'check for same IDs allowed (in book adding)
    line = ReadLine(filePath, 4)
    If line = "" Then enableSameIDs = "False"
    If line = "True" Then enableSameIDs = "True"
    If line = "False" Then enableSameIDs = "False"
    
    'check for loan checking (is already borrowed, has non-borrow status, etc.)
    line = ReadLine(filePath, 5)
    If line = "" Then checkLoans = "True"
    If line = "True" Then checkLoans = "True"
    If line = "False" Then checkLoans = "False"
    
End Sub

Public Function ReadLine(fileName As String, linenum As Long) As String
    Dim fileNum As Integer
    Dim currentLine As Long
    Dim tempLine As String
    
    On Error GoTo ErrorHandler
    
    ' Check if file exists
    If Dir(fileName) = "" Then
        ReadLine = ""
        Exit Function
    End If
    
    fileNum = FreeFile
    Open fileName For Input As #fileNum
    currentLine = 0
    
    ' Read line by line until we find the requested line or EOF
    Do While Not EOF(fileNum)
        currentLine = currentLine + 1
        Line Input #fileNum, tempLine
        
        If currentLine = linenum Then
            ReadLine = Trim$(tempLine)  ' Return trimmed content
            Close #fileNum
            Exit Function
        End If
    Loop
    
    Close #fileNum
    ReadLine = ""  ' Line doesn't exist, return empty
    Exit Function
    
ErrorHandler:
    If fileNum > 0 Then Close #fileNum
    ReadLine = ""  ' Any error = empty string
End Function

Public Function TrimField(field As String) As String
    field = Trim(field)
    If Left(field, 1) = """" And Right(field, 1) = """" Then
        TrimField = Mid(field, 2, Len(field) - 2)
    Else
        TrimField = field
    End If
End Function




