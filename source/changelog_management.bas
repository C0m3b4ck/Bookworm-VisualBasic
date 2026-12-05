Attribute VB_Name = "changelog_management"
Option Explicit

Public Sub WriteChangelog()
    'create changelog file
    If Dir(App.Path & "\settings.txt") = "" Then
        Dim settingsPath As String
        settingsPath = App.Path & "\changelog.txt"
        CreateTextFile ("changelog")
        Call WriteLineToFile("changelog", "Changelog for BookwormVB 1.5.8, February 19, 2026" & vbNewLine & _
        "* removed all button underscores" & vbNewLine & _
        "* made some menus slimmer" & vbNewLine & _
        "* removed broken keybinds" & vbNewLine & _
        "* saves current user name to worklog, added it to welcome message" & vbNewLine)
        MsgBox "Made changelog in current directory! Please read for any current information!", vbInformation
    End If
End Sub

