Attribute VB_Name = "form_management"
' no option explicit as forms are present

Public userStatus As Integer
Public userID As String

Public Sub BookwormEntry()
    Call WriteChangelog
    doDebug = False ' suppress messages and any potential log file
    'load settings if it exists
    Dim settingsPath As String
    settingsPath = App.Path & "\settings.txt"
    If Dir(settingsPath) <> "" Then
        Call LoadSettings
    End If
End Sub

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
