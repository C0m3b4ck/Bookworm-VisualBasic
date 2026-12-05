Attribute VB_Name = "settings_management"
Option Explicit

Public Sub SaveDefaultSettings()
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
    
    If doDebug = True Then MsgBox "SAVED settings to: " & filePath  ' CONFIRM it worked
    Exit Sub
    
ErrorHandler:
    MsgBox "SAVE ERROR: " & Err.Description & vbCrLf & "Path: " & filePath
End Sub

Public Sub SaveSettings()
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
    
    If doDebug = True Then MsgBox "SAVED settings to: " & filePath  ' CONFIRM it worked
    Exit Sub
    
ErrorHandler:
    MsgBox "SAVE ERROR: " & Err.Description & vbCrLf & "Path: " & filePath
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
