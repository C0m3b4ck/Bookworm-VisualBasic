Attribute VB_Name = "business_layer"
Option Explicit

Public gRunPath As String
Public csvFile As String
Public userRole As Integer

Public Sub MakeLoginCSV()
    gRunPath = App.Path
    csvFile = gRunPath & "\users.csv"
    If doDebug = True Then MsgBox "CSV File path: " & csvFile, vbOKOnly, "CSV DB PATH"

    ' Create CSV file with header if it does not exist (NEW ORDER: username_hash,password_hash,role,user_id)
    If Dir(csvFile) = "" Then
        Dim fnum As Integer
        fnum = FreeFile
        Open csvFile For Output As #fnum
        Print #fnum, "username_hash,password_hash,role,user_id"  ' status(role) is now 3rd column
        Close #fnum
        If doDebug = True Then MsgBox "CSV 'database' created at: " & csvFile, vbInformation, "CSV Created"
    End If
End Sub

Public Function VerifyLogin(username_raw As String, password_raw As String) As Boolean
    Dim fnum As Integer
    Dim line As String
    Dim fields() As String
    Dim usernameHash As String
    Dim passwordHash As String
    usernameHash = CryptoMd5Text(username_raw)
    passwordHash = CryptoMd5Text(password_raw)
    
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
                VerifyLogin = True
                userRole = Val(fields(2)) ' Use Val instead of CInt for safety
                Exit Do
            End If
        End If
        VerifyLogin = False
NextLine:
    Loop
    
    Close #fnum
errHandler:
    MsgBox "Error accessing user data file: " & Err.Description, vbCritical, "Error"
    If fnum > 0 Then Close #fnum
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
