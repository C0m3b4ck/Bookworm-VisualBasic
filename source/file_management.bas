Attribute VB_Name = "file_management"
Option Explicit

Public Function DoesFolderExist(FolderPath As String) As Boolean
    DoesFolderExist = (Dir(FolderPath, vbDirectory) <> "")
End Function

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
