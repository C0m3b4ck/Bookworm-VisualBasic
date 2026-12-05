Attribute VB_Name = "language_management"
Option Explicit

Public isEnglish As Boolean
Public defaultLanguage As String
Public language_path As String
Public englishus_languages As String
Public englishus_path As String

Public Sub LoadLanguageData(filePath As String) ' loads language data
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

Public Sub RecreateLanguageFolder()
        If doDebug = True Then MsgBox "Language folder not found! Creating...", vbInformation
        language_path = App.Path & "\languages\"
        MkDir (language_path)
End Sub

Public Sub RecreateEnglishUS()
    'check if English-US exists, if not - recreate
    language_path = App.Path & "\languages\"
    englishus_path = App.Path & "\" & "englishus.txt"
        If doDebug = True Then MsgBox "English-US not found! Recreating language file...", vbInformation
        
        'creation logic
        CreateTextFile ("englishus")
        Call WriteLineToFile("englishus", _
        "language" & vbNewLine & _
        "English US" & vbNewLine & _
        "Western" & vbNewLine & _
        "testlinehere,10,True" & vbNewLine _
        )
        
        'move to \languages\ folder
        FileCopy englishus_path, language_path & Dir(englishus_path)
        Kill englishus_path
End Sub
