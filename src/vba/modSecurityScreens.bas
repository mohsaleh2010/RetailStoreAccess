Attribute VB_Name = "modSecurityScreens"
'==============================================================================
' modSecurityScreens  -  Retail Store Management System (Phase 10)
'
' Behaviour of the screens:
'   frmLogin            login (start-up form in user mode)
'   frmMain             MainOpen: nobody logged in, or this computer is not activated -> login;
'                       nav buttons follow permissions
'   frmChangePassword   own password, forced change, or set by the administrator
'   frmUsers            users (data screen; extra buttons and status line here)
'   frmRoles            permissions of each role (lines in local table tmpRolePermissions)
'   frmUserScreens      screens of one user, with add / edit / delete in each (tmpUserScreens)
'   frmBackup           backup / restore
' Logic is in modSecurity and modBackup.
'==============================================================================
Option Compare Database
Option Explicit

'==============================================================================
' Login / logout
'==============================================================================
Public Sub LoginLoad(ByVal frm As Access.Form)
    Dim msg As String
    Calendar = vbCalGreg
    If Not g_SilentMode Then                 ' (tests open every screen while logged in)
        On Error Resume Next
        MaximizeAccessWindow                 ' full screen from the first window
        If Not IsDeveloperMode() Then HideAccessUI
        TempVars.Remove "UserID"
        On Error GoTo 0
        msg = CheckServerAtStartup()                   ' modSqlServer: the data on a server that does not answer
        If Len(msg) > 0 Then
            frm!lblMessage.Caption = Tr(msg)
            frm!lblMessage.ForeColor = CLR_DANGER
            ShowWarning msg
            Exit Sub
        End If
        msg = StaleAccessWarning()                     ' the real data is on the server, this PC on the old file
        If Len(msg) > 0 Then ShowWarning msg
        msg = ServerQueriesWarning()                   ' modServerQueries: the server views of another version
        If Len(msg) > 0 Then ShowWarning msg
    End If
    frm!lblStoreName.Caption = Tr(Nz(SettingValue("StoreName"), APP_TITLE))
    frm!txtUsername.Value = GetSetting("RetailStore", "Login", "LastUser", "")
    If IsNull(DbValue("SELECT PasswordHash FROM Employees WHERE EmployeeID = 1")) Then
        frm!lblMessage.Caption = Tr("الدخول الأول: اسم المستخدم admin بدون كلمة مرور، وسيُطلب منك تعيينها.")
        frm!lblMessage.ForeColor = CLR_PRIMARY
        frm!txtUsername.Value = "admin"
    End If
    If Len(Nz(frm!txtUsername.Value, "")) > 0 Then
        SafeFocus frm!txtPassword
    Else
        SafeFocus frm!txtUsername
    End If
End Sub

Public Sub LoginKeyDown(ByVal frm As Access.Form, ByRef KeyCode As Integer, ByVal IsPassword As Boolean)
    If KeyCode <> vbKeyReturn Then Exit Sub
    KeyCode = 0
    If IsPassword Then
        DoLogin frm
    Else
        SafeFocus frm!txtPassword
    End If
End Sub

Public Function DoLogin(ByVal frm As Access.Form) As Boolean
    Dim msg As String, id As Long, user As String
    user = Trim$(Nz(frm!txtUsername.Value, ""))
    If Len(user) = 0 Then
        frm!lblMessage.Caption = Tr("اكتب اسم المستخدم.")
        SafeFocus frm!txtUsername
        Exit Function
    End If
    msg = LoginUser(user, Nz(frm!txtPassword.Value, ""), id)
    frm!txtPassword.Value = Null
    If Len(msg) > 0 Then
        frm!lblMessage.Caption = Tr(msg)
        frm!lblMessage.ForeColor = CLR_DANGER
        SafeFocus frm!txtPassword
        Exit Function
    End If
    SaveSetting "RetailStore", "Login", "LastUser", user
    DoLogin = True
    If g_SilentMode Then Exit Function          ' tests stop here
    DoCmd.Close acForm, frm.Name
    If NeedsPasswordChange(id) Then
        DoCmd.OpenForm "frmChangePassword", acNormal, , , , acDialog, "FORCE"
        If NeedsPasswordChange(id) Then          ' closed without choosing a password
            LogoutUser False
            Exit Function
        End If
    End If
    If Not IsDeveloper() And Not IsActivated() Then  ' copy protection (modActivation)
        If IsAdministrator() Then
            DoCmd.OpenForm "frmActivation", acNormal, , , , acDialog, "LOGIN"
        Else
            ShowWarning "البرنامج غير مفعّل على هذا الجهاز." & vbCrLf & "يجب أن يفعّله مدير النظام قبل الاستخدام."
        End If
        If Not IsActivated() Then
            LogoutUser False
            Exit Function
        End If
    End If
    DoCmd.OpenForm "frmMain"
    MaximizeScreen "frmMain"
End Function

Public Sub LoginExit()
    Application.Quit acQuitSaveNone
End Sub

Public Function MainOpen(ByVal frm As Access.Form) As Boolean
    ' frmMain opens only for a logged-in user (tests run as the administrator).
    If g_SilentMode Then
        MainOpen = True
    ElseIf CurrentUserID() > 0 And (IsDeveloper() Or IsActivated()) Then
        MainOpen = True
    Else
        DoCmd.OpenForm "frmLogin"
    End If
End Function

Public Sub ApplyNavPermissions(ByVal frm As Access.Form)
    ' Side-menu buttons and dashboard tiles of screens the user may not open are disabled;
    ' such a tile is also shown in grey.
    Dim ctl As Access.Control, allowed As Boolean
    For Each ctl In frm.Controls
        If (Left$(ctl.Name, 6) = "btnNav" Or Left$(ctl.Name, 7) = "btnTile") And Len(ctl.Tag) > 0 Then
            allowed = CanOpenScreen(ctl.Tag, True)
            ctl.Enabled = allowed
            If Left$(ctl.Name, 7) = "btnTile" And Not allowed Then
                frm.Controls("boxNav" & Mid$(ctl.Name, 8)).BackColor = RGB(205, 210, 218)
            ElseIf Left$(ctl.Name, 6) = "btnNav" And Not allowed Then
                ' the side-menu button is transparent: its caption and icon show it is closed
                frm.Controls("lblNav" & Mid$(ctl.Name, 7)).ForeColor = RGB(120, 134, 156)
                frm.Controls("ico" & Mid$(ctl.Name, 7)).ForeColor = RGB(120, 134, 156)
            End If
        End If
    Next
End Sub

Public Sub LogoutUser(Optional ByVal Ask As Boolean = True)
    Dim i As Long
    If Ask Then
        If Not AskYesNo("هل تريد تسجيل الخروج؟") Then Exit Sub
        OfferBackupOnExit
    End If
    LogAction "LOGOUT"
    For i = Forms.Count - 1 To 0 Step -1
        DoCmd.Close acForm, Forms(i).Name, acSaveNo
    Next
    On Error Resume Next
    TempVars.Remove "UserID"
    TempVars.Remove "LowStockAlertShown"
    TempVars.Remove "RecurringAlertShown"
    TempVars.Remove "InstallmentsAlertShown"
    TempVars.Remove "HrAlertShown"
    TempVars.Remove "ApprovalAlertShown"
    On Error GoTo 0
    DoCmd.OpenForm "frmLogin"
End Sub

'==============================================================================
' Password
' OpenArgs: Null = own password; "FORCE" = must choose one now; EmployeeID = set by admin
'==============================================================================
Public Sub ChangePasswordLoad(ByVal frm As Access.Form)
    Dim target As Long, forced As Boolean
    forced = (Nz(frm.OpenArgs, "") = "FORCE")
    If IsNumeric(Nz(frm.OpenArgs, "")) Then target = CLng(frm.OpenArgs)
    If target > 0 And target <> CurrentUserID() Then
        If Not HasPermission("USERS") Then
            ShowWarning "لا تملك صلاحية تعيين كلمات المرور."
            frm!btnSave.Enabled = False
            Exit Sub
        End If
        SafeFocus frm!txtNew                       ' a focused control cannot be hidden
        frm!lblFor.Caption = Tr("تعيين كلمة مرور: " & Nz(DLookup("EmployeeName & ' (' & Username & ')'", "Employees", _
                             "EmployeeID = " & target), ""))
        frm!txtOld.Visible = False
        frm!lblOld.Visible = False
        frm!chkMustChange.Value = True
    Else
        SafeFocus frm!txtNew
        frm!lblFor.Caption = Tr(IIf(forced, "اختر كلمة مرور جديدة للمتابعة: ", "تغيير كلمة المرور: ") & CurrentUserName())
        frm!txtOld.Visible = Not forced And Not IsNull(DbValue("SELECT PasswordHash FROM Employees WHERE EmployeeID = " & _
                                                              CurrentUserID()))
        frm!lblOld.Visible = frm!txtOld.Visible
        frm!chkMustChange.Visible = False
        frm!lblMustChange.Visible = False
    End If
    frm!lblRules.Caption = Tr(MIN_PASSWORD_LENGTH & " أحرف على الأقل، ولا تساوي اسم المستخدم")
End Sub

Public Function SaveChangedPassword(ByVal frm As Access.Form) As Boolean
    Dim msg As String, target As Long
    If IsNumeric(Nz(frm.OpenArgs, "")) Then target = CLng(frm.OpenArgs)
    If target > 0 And target <> CurrentUserID() Then
        If Nz(frm!txtNew.Value, "") <> Nz(frm!txtConfirm.Value, "") Then
            msg = "تأكيد كلمة المرور لا يطابق كلمة المرور الجديدة."
        ElseIf Not HasPermission("USERS") Then
            msg = "لا تملك صلاحية تعيين كلمات المرور."
        Else
            msg = SetUserPassword(target, Nz(frm!txtNew.Value, ""), Nz(frm!chkMustChange.Value, True))
        End If
    Else
        msg = ChangeOwnPassword(Nz(frm!txtOld.Value, ""), Nz(frm!txtNew.Value, ""), Nz(frm!txtConfirm.Value, ""), _
                                frm!txtOld.Visible)
    End If
    frm!txtNew.Value = Null
    frm!txtConfirm.Value = Null
    frm!txtOld.Value = Null
    If Len(msg) > 0 Then
        ShowWarning msg
        Exit Function
    End If
    ShowInfo "تم حفظ كلمة المرور."
    SaveChangedPassword = True
    DoCmd.Close acForm, frm.Name
End Function

Public Sub CancelChangePassword(ByVal frm As Access.Form)
    DoCmd.Close acForm, frm.Name
End Sub

'==============================================================================
' Users screen (frmUsers, a data screen on Employees)
'==============================================================================
Public Sub UserCurrent(ByVal frm As Access.Form)
    Dim state As String
    If frm.NewRecord Then
        state = "بعد الحفظ عيّن كلمة المرور من زر «كلمة المرور»."
    ElseIf IsNull(frm!PasswordHash.Value) Then
        state = "لم تُعيَّن كلمة مرور بعد، ولا يستطيع هذا المستخدم الدخول."
    ElseIf Nz(frm!LockedUntil.Value, 0) > Now Then
        state = "الحساب مقفل حتى " & Format$(frm!LockedUntil.Value, "hh:nn") & " بسبب محاولات خاطئة."
    ElseIf frm!MustChangePassword.Value Then
        state = "كلمة مرور مؤقتة: سيُطلب تغييرها عند الدخول."
    Else
        state = "كلمة المرور معيّنة."
    End If
    frm!lblPasswordState.Caption = Tr(state)
End Sub

Public Sub UnlockUser(ByVal frm As Access.Form)
    If frm.NewRecord Or IsNull(frm!EmployeeID.Value) Then Exit Sub
    If Not HasPermission("USERS") Then
        ShowWarning "لا تملك صلاحية إدارة المستخدمين."
        Exit Sub
    End If
    CurrentDb.Execute "UPDATE Employees SET FailedLoginCount = 0, LockedUntil = Null WHERE EmployeeID = " & _
                      frm!EmployeeID.Value, dbFailOnError + dbSeeChanges
    LogAction "USER_UNLOCK", "Employees", CStr(frm!EmployeeID.Value)
    frm.Refresh
    UserCurrent frm
    ShowInfo "تم فك قفل الحساب."
End Sub

'==============================================================================
' Roles and permissions
'==============================================================================
Public Sub RolesLoad(ByVal frm As Access.Form)
    EnsureLocalTables
    frm!cboRole.Value = 3                       ' cashier: the role most often adjusted
    RolePicked frm
End Sub

Public Sub RolePicked(ByVal frm As Access.Form)
    Dim roleID As Long, locked As Boolean
    roleID = Nz(frm!cboRole.Value, 0)
    CurrentDb.Execute "DELETE FROM tmpRolePermissions", dbFailOnError + dbSeeChanges
    CurrentDb.Execute Tr("INSERT INTO tmpRolePermissions (PermissionKey, PermissionName, ModuleName, SortOrder, Granted) " & _
        "SELECT p.PermissionKey, p.PermissionName, p.ModuleName, p.SortOrder, " & _
        "IIf(r.PermissionKey Is Null, False, True) FROM [@Permissions] AS p LEFT JOIN " & _
        "(SELECT PermissionKey FROM RolePermissions WHERE RoleID = " & roleID & ") AS r " & _
        "ON p.PermissionKey = r.PermissionKey"), dbFailOnError + dbSeeChanges      ' the names in the interface language
    frm!subPermissions.Form.Requery
    frm!lblRoleInfo.Caption = Tr(Nz(DLookup("Description", "Roles", "RoleID = " & roleID), " ") & "   (" & _
        DCount("*", "Employees", "RoleID = " & roleID & " AND IsActive <> 0 AND IsDeveloper = 0") & " مستخدم)")
    locked = (roleID = ADMIN_ROLE_ID)
    frm!subPermissions.Form.AllowEdits = Not locked
    SafeFocus frm!cboRole
    frm!btnSaveRole.Enabled = Not locked
    frm!btnAll.Enabled = Not locked
    frm!btnNone.Enabled = Not locked
    frm!lblLockedNote.Caption = Tr(IIf(locked, "دور مدير النظام يملك كل الصلاحيات دائمًا ولا يمكن تقييده.", " "))
End Sub

Public Sub RoleSelectAll(ByVal frm As Access.Form, ByVal Granted As Boolean)
    CurrentDb.Execute "UPDATE tmpRolePermissions SET Granted = " & IIf(Granted, "True", "False"), dbFailOnError + dbSeeChanges
    frm!subPermissions.Form.Requery
End Sub

Public Function SaveRolePermissions(ByVal frm As Access.Form) As Boolean
    Dim rs As DAO.Recordset, keys As String, msg As String
    If Not CanScreenAction(frm.Name, "EDIT") Then Exit Function      ' frmUserScreens
    If frm!subPermissions.Form.Dirty Then frm!subPermissions.Form.Dirty = False
    Set rs = CurrentDb.OpenRecordset("SELECT PermissionKey FROM tmpRolePermissions WHERE Granted = True", dbOpenSnapshot)
    Do Until rs.EOF
        keys = keys & IIf(Len(keys) > 0, ",", "") & rs!PermissionKey
        rs.MoveNext
    Loop
    rs.Close
    msg = SaveRolePermissionSet(Nz(frm!cboRole.Value, 0), keys)
    If Len(msg) > 0 Then
        ShowWarning msg
        Exit Function
    End If
    ShowInfo "تم حفظ صلاحيات الدور. تسري عند الفتح التالي لكل شاشة."
    SaveRolePermissions = True
End Function

Public Function SaveRolePermissionSet(ByVal RoleID As Long, ByVal KeyList As String) As String
    ' Replaces the permissions of a role with KeyList ("KEY1,KEY2"). The administrator role is fixed.
    Dim ws As DAO.Workspace, db As DAO.Database, k As Variant, inTrans As Boolean
    On Error GoTo EH
    If Not HasPermission("USERS") Then
        SaveRolePermissionSet = "لا تملك صلاحية إدارة الصلاحيات."
        Exit Function
    End If
    If RoleID = ADMIN_ROLE_ID Then
        SaveRolePermissionSet = "دور مدير النظام يملك كل الصلاحيات دائمًا."
        Exit Function
    End If
    If IsNull(DbValue("SELECT RoleID FROM Roles WHERE RoleID = " & RoleID)) Then
        SaveRolePermissionSet = "اختر الدور."
        Exit Function
    End If
    Set db = CurrentDb
    Set ws = DBEngine.Workspaces(0)
    ws.BeginTrans
    inTrans = True
    db.Execute "DELETE FROM RolePermissions WHERE RoleID = " & RoleID, dbFailOnError + dbSeeChanges
    If Len(KeyList) > 0 Then
        For Each k In Split(KeyList, ",")
            db.Execute "INSERT INTO RolePermissions (RoleID, PermissionKey) VALUES (" & RoleID & ", " & _
                       SqlText(Trim$(CStr(k))) & ")", dbFailOnError + dbSeeChanges
        Next
    End If
    ws.CommitTrans
    inTrans = False
    LogAction "ROLE_PERMISSIONS", "Roles", CStr(RoleID), KeyList
    Exit Function
EH:
    SaveRolePermissionSet = "تعذر الحفظ: " & Err.Description
    If inTrans Then ws.Rollback
End Function

'==============================================================================
' Screens of a user (frmUserScreens + frmUserScreenLines on the local table tmpUserScreens)
' A user with "صلاحيات شاشات خاصة" (Employees.CustomScreens) opens only the screens of his
' rows in UserScreens, with the add / edit / delete chosen there; any other user follows his role.
'==============================================================================
Public Sub UserScreensLoad(ByVal frm As Access.Form)
    EnsureLocalTables
    frm!cboUser.Value = Nz(DbValue("SELECT TOP 1 EmployeeID FROM Employees WHERE IsDeveloper = 0 AND RoleID <> " & _
                                   ADMIN_ROLE_ID & " ORDER BY EmployeeName, EmployeeID"), frm!cboUser.ItemData(0))
    UserScreensPicked frm
End Sub

Public Sub UserScreensPicked(ByVal frm As Access.Form)
    Dim uid As Long, custom As Boolean
    uid = Nz(frm!cboUser.Value, 0)
    custom = UsesCustomScreens(uid)
    FillUserScreens uid, Not custom
    frm!chkCustom.Value = custom
    ShowUserScreensState frm
End Sub

Public Sub UserScreensCustomChanged(ByVal frm As Access.Form)
    ' switched on: the grid starts from what the user has now; switched off: back to the role
    If Not Nz(frm!chkCustom.Value, False) Then FillUserScreens Nz(frm!cboUser.Value, 0), True
    ShowUserScreensState frm
End Sub

Public Sub UserScreensFromRole(ByVal frm As Access.Form)
    FillUserScreens Nz(frm!cboUser.Value, 0), True
    ShowUserScreensState frm
End Sub

Public Sub UserScreensAll(ByVal frm As Access.Form, ByVal Granted As Boolean)
    Dim g As String
    g = IIf(Granted, "True", "False")
    CurrentDb.Execute "UPDATE tmpUserScreens SET CanOpen = " & g & ", CanAdd = " & g & " AND HasAdd, CanEdit = " & g & _
                      " AND HasEdit, CanDelete = " & g & " AND HasDelete", dbFailOnError + dbSeeChanges
    frm!subScreens.Form.Requery
End Sub

Public Sub UserScreenLineChanged(ByVal sf As Access.Form, ByVal FieldName As String)
    ' An action the screen does not have stays off; an action opens the screen; closing the screen
    ' removes its actions.
    If FieldName = "CanOpen" Then
        If Not Nz(sf!CanOpen.Value, False) Then
            sf!CanAdd.Value = False
            sf!CanEdit.Value = False
            sf!CanDelete.Value = False
        End If
    ElseIf Nz(sf(FieldName).Value, False) Then
        If Not Nz(sf("Has" & Mid$(FieldName, 4)).Value, False) Then
            sf(FieldName).Value = False
            ShowInfo "هذا الإجراء غير موجود في شاشة «" & sf!ScreenTitle.Value & "»."
        Else
            sf!CanOpen.Value = True
        End If
    End If
    sf.Dirty = False
End Sub

Public Sub FillUserScreens(ByVal EmployeeID As Long, ByVal FromRole As Boolean)
    ' tmpUserScreens: every screen with what the user may do there - his own rows (UserScreens), or
    ' what his role gives (the role permission of the screen, and every action of an opened screen).
    Dim db As DAO.Database, roleID As Long
    Set db = CurrentDb
    roleID = Nz(DbValue("SELECT RoleID FROM Employees WHERE EmployeeID = " & EmployeeID), 0)
    db.Execute "DELETE FROM tmpUserScreens", dbFailOnError + dbSeeChanges
    db.Execute Tr("INSERT INTO tmpUserScreens (ScreenName, ScreenTitle, ModuleName, SortOrder, HasAdd, HasEdit, " & _
        "HasDelete, CanOpen, CanAdd, CanEdit, CanDelete) SELECT s.ScreenName, s.ScreenTitle, s.ModuleName, s.SortOrder, " & _
        "s.HasAdd, s.HasEdit, s.HasDelete, False, False, False, False FROM [@Screens] AS s"), dbFailOnError + dbSeeChanges
    If Not FromRole Then
        db.Execute "UPDATE tmpUserScreens AS t INNER JOIN UserScreens AS u ON t.ScreenName = u.ScreenName " & _
            "SET t.CanOpen = u.CanOpen, t.CanAdd = u.CanAdd AND t.HasAdd, t.CanEdit = u.CanEdit AND t.HasEdit, " & _
            "t.CanDelete = u.CanDelete AND t.HasDelete WHERE u.EmployeeID = " & EmployeeID, dbFailOnError + dbSeeChanges
    Else
        If roleID = ADMIN_ROLE_ID Then
            db.Execute "UPDATE tmpUserScreens SET CanOpen = True", dbFailOnError + dbSeeChanges
        Else
            db.Execute "UPDATE tmpUserScreens AS t INNER JOIN Screens AS s ON t.ScreenName = s.ScreenName " & _
                "SET t.CanOpen = True WHERE s.PermissionKey Is Null OR s.PermissionKey IN " & _
                "(SELECT PermissionKey FROM RolePermissions WHERE RoleID = " & roleID & ")", dbFailOnError + dbSeeChanges
        End If
        db.Execute "UPDATE tmpUserScreens SET CanAdd = CanOpen AND HasAdd, CanEdit = CanOpen AND HasEdit, " & _
                   "CanDelete = CanOpen AND HasDelete", dbFailOnError + dbSeeChanges
    End If
    db.Execute "UPDATE tmpUserScreens SET ActionsNote = IIf(HasAdd Or HasEdit Or HasDelete, Mid(IIf(HasAdd, " & _
        "'، إضافة', '') & IIf(HasEdit, '، تعديل', '') & IIf(HasDelete, '، حذف', ''), 3), 'فتح وعرض فقط')", dbFailOnError + dbSeeChanges
End Sub

Private Sub ShowUserScreensState(ByVal frm As Access.Form)
    Dim uid As Long, isAdmin As Boolean, custom As Boolean
    uid = Nz(frm!cboUser.Value, 0)
    isAdmin = (Nz(DbValue("SELECT RoleID FROM Employees WHERE EmployeeID = " & uid), 0) = ADMIN_ROLE_ID)
    custom = Nz(frm!chkCustom.Value, False) And Not isAdmin
    SafeFocus frm!cboUser                         ' a button that has the focus cannot be disabled
    frm!subScreens.Form.Requery
    frm!subScreens.Form.AllowEdits = custom
    frm!chkCustom.Enabled = Not isAdmin
    frm!btnFromRole.Enabled = custom
    frm!btnAll.Enabled = custom
    frm!btnNone.Enabled = custom
    frm!btnSaveScreens.Enabled = Not isAdmin
    frm!lblUserInfo.Caption = Tr("الدور: " & Nz(DbValue(Tr("SELECT r.RoleName FROM Employees AS e INNER JOIN [@Roles] AS r " & _
                              "ON e.RoleID = r.RoleID WHERE e.EmployeeID = " & uid)), "-"))
    If isAdmin Then
        frm!lblNote.Caption = Tr("مدير النظام يفتح كل الشاشات بكل الصلاحيات دائمًا.")
    ElseIf custom Then
        frm!lblNote.Caption = Tr("حدد الشاشات والإجراءات ثم اضغط «حفظ». الصلاحيات الخاصة (تقارير الأرباح، تعديل السعر، " & _
                              "الخصم...) تبقى من دور المستخدم في شاشة الأدوار.")
    Else
        frm!lblNote.Caption = Tr("المستخدم يتبع صلاحيات دوره كما في القائمة. فعّل «صلاحيات شاشات خاصة» لتحديد شاشاته وحده.")
    End If
End Sub

Public Function SaveUserScreens(ByVal frm As Access.Form) As Boolean
    Dim msg As String
    If Not CanScreenAction(frm.Name, "EDIT") Then Exit Function      ' frmUserScreens
    If frm!subScreens.Form.Dirty Then frm!subScreens.Form.Dirty = False
    msg = SaveUserScreensFor(Nz(frm!cboUser.Value, 0), Nz(frm!chkCustom.Value, False))
    If Len(msg) > 0 Then
        ShowWarning msg
        Exit Function
    End If
    ShowUserScreensState frm
    ShowInfo "تم حفظ صلاحيات الشاشات. تسري من الدخول التالي للمستخدم."
    SaveUserScreens = True
End Function

Public Function SaveUserScreensFor(ByVal EmployeeID As Long, ByVal Custom As Boolean) As String
    ' Saves the grid (tmpUserScreens) for the user; Custom = False: back to the screens of his role.
    Dim ws As DAO.Workspace, db As DAO.Database, inTrans As Boolean, roleID As Variant
    On Error GoTo EH
    If Not HasPermission("USERS") Then
        SaveUserScreensFor = "لا تملك صلاحية إدارة المستخدمين."
        Exit Function
    End If
    roleID = DbValue("SELECT RoleID FROM Employees WHERE EmployeeID = " & EmployeeID & " AND IsDeveloper = 0")
    If IsNull(roleID) Then
        SaveUserScreensFor = "اختر المستخدم."
    ElseIf roleID = ADMIN_ROLE_ID Then
        SaveUserScreensFor = "مدير النظام يفتح كل الشاشات بكل الصلاحيات دائمًا."
    ElseIf EmployeeID = CurrentUserID() Then
        SaveUserScreensFor = "لا يمكنك تغيير صلاحياتك بنفسك."
    ElseIf Custom And Nz(DbValue("SELECT COUNT(*) FROM tmpUserScreens WHERE CanOpen <> 0"), 0) = 0 Then
        SaveUserScreensFor = "اختر شاشة واحدة على الأقل، أو ألغِ «صلاحيات شاشات خاصة»."
    End If
    If Len(SaveUserScreensFor) > 0 Then Exit Function
    Set db = CurrentDb
    Set ws = DBEngine.Workspaces(0)
    ws.BeginTrans
    inTrans = True
    db.Execute "DELETE FROM UserScreens WHERE EmployeeID = " & EmployeeID, dbFailOnError + dbSeeChanges
    If Custom Then
        db.Execute "INSERT INTO UserScreens (EmployeeID, ScreenName, CanOpen, CanAdd, CanEdit, CanDelete) SELECT " & _
            EmployeeID & ", ScreenName, CanOpen, CanOpen AND CanAdd AND HasAdd, CanOpen AND CanEdit AND HasEdit, " & _
            "CanOpen AND CanDelete AND HasDelete FROM tmpUserScreens", dbFailOnError + dbSeeChanges
    End If
    db.Execute "UPDATE Employees SET CustomScreens = " & IIf(Custom, "True", "False") & " WHERE EmployeeID = " & _
               EmployeeID, dbFailOnError + dbSeeChanges
    ws.CommitTrans
    inTrans = False
    LogAction "USER_SCREENS", "Employees", CStr(EmployeeID), IIf(Custom, "custom", "role")
    Exit Function
EH:
    SaveUserScreensFor = "تعذر الحفظ: " & Err.Description
    If inTrans Then ws.Rollback
End Function

'==============================================================================
' Backup screen
'==============================================================================
Public Sub BackupLoad(ByVal frm As Access.Form)
    Calendar = vbCalGreg
    If IsLinkedToServer() Then
        frm!lblDataFile.Caption = Tr("قاعدة البيانات: ") & DataLocation()
    Else
        frm!lblDataFile.Caption = Tr("ملف البيانات: " & BackendFilePath())
    End If
    BackupRefreshList frm
End Sub

Public Sub BackupRefreshList(ByVal frm As Access.Form)
    Dim folder As String, names As String, v As Variant, rows As String, i As Long, arr() As String
    Dim lastDate As Variant
    lastDate = LastBackupDate()
    frm!lblLast.Caption = Tr("آخر نسخة: " & IIf(IsNull(lastDate), "لا توجد", GDate(lastDate, True)) & _
        "    يُحتفظ بآخر " & Nz(SettingValue("BackupKeepCount"), 30) & " نسخة")
    If IsLinkedToServer() Then                   ' plan 5C: the server's backups (full paths on the server)
        folder = ServerBackupFolder()
        frm!lblFolder.Caption = Tr("مجلد النسخ على الخادم: " & IIf(Len(folder) > 0, folder, "المجلد الافتراضي للخادم"))
        frm!lstBackups.RowSource = Tr("""الملف"";""التاريخ"";""الحجم""") & ServerBackupRows()
        Exit Sub
    End If
    folder = BackupFolderPath()
    frm!lblFolder.Caption = Tr("المجلد: " & folder)
    names = BackupList(folder, BaseNameOfFile(BackendFilePath()))
    rows = """الملف"";""التاريخ"";""الحجم"""
    If Len(names) > 0 Then
        arr = Split(names, "|")
        For i = UBound(arr) To 0 Step -1         ' newest first (names sort by time)
            v = folder & "\" & arr(i)
            rows = rows & ";""" & arr(i) & """;""" & GDate(FileDateTime(v), True) & """;""" & _
                   Format$(FileLen(v) / 1048576, "0.0") & " MB"""
        Next
    End If
    frm!lstBackups.RowSource = Tr(rows)
End Sub

Private Function BaseNameOfFile(ByVal FullPath As String) As String
    Dim f As String
    f = Mid$(FullPath, InStrRev(FullPath, "\") + 1)
    If InStrRev(f, ".") > 0 Then f = Left$(f, InStrRev(f, ".") - 1)
    BaseNameOfFile = f
End Function

Public Function BackupRun(ByVal frm As Access.Form) As Boolean
    Dim msg As String, file As String
    DoCmd.Hourglass True
    msg = BackupNow(file)
    DoCmd.Hourglass False
    If Len(msg) > 0 Then
        ShowWarning msg
    Else
        ShowInfo "تمت النسخة الاحتياطية بنجاح وتم التحقق منها:" & vbCrLf & file
        BackupRun = True
    End If
    BackupRefreshList frm
End Function

Public Sub BackupRestoreSelected(ByVal frm As Access.Form)
    Dim file As String, msg As String
    If IsNull(frm!lstBackups.Value) Then
        ShowWarning "اختر النسخة من القائمة أولًا."
        Exit Sub
    End If
    If IsLinkedToServer() Then
        file = frm!lstBackups.Value                     ' the full path on the server
    Else
        file = BackupFolderPath() & "\" & frm!lstBackups.Value
    End If
    If Not AskYesNo("ستُستبدل كل البيانات الحالية بالنسخة:" & vbCrLf & frm!lstBackups.Value & vbCrLf & vbCrLf & _
                    "كل ما سُجّل بعد تاريخ هذه النسخة سيُفقد (تُحفظ نسخة وقائية من البيانات الحالية أولًا)." & _
                    vbCrLf & "يجب أن يكون البرنامج مغلقًا على كل الأجهزة الأخرى. هل تريد المتابعة؟") Then Exit Sub
    If Not AskYesNo("تأكيد أخير: استعادة النسخة " & frm!lstBackups.Value & "؟") Then Exit Sub
    DoCmd.Hourglass True
    msg = RestoreBackup(file)
    DoCmd.Hourglass False
    If Len(msg) > 0 Then
        ShowError msg
        Exit Sub
    End If
    ShowInfo "تمت الاستعادة. سيُغلق البرنامج الآن، افتحه من جديد."
    Application.Quit acQuitSaveNone
End Sub

Public Sub BackupOpenFolder()
    If IsLinkedToServer() Then
        If Len(ServerBackupFolder()) = 0 Or Len(Dir$(ServerBackupFolder(), vbDirectory)) = 0 Then
            ShowInfo "النسخ على جهاز الخادم في: " & IIf(Len(ServerBackupFolder()) > 0, ServerBackupFolder(), "المجلد الافتراضي لـ SQL Server")
            Exit Sub
        End If
        Application.FollowHyperlink ServerBackupFolder()
        Exit Sub
    End If
    Application.FollowHyperlink BackupFolderPath()
End Sub

Public Sub BackupChooseFolder(ByVal frm As Access.Form)
    If Not HasPermission("SETTINGS") And Not HasPermission("BACKUP") Then Exit Sub
    With Application.FileDialog(4)          ' msoFileDialogFolderPicker
        .Title = "اختر مجلد النسخ الاحتياطي (يفضل قرص آخر أو فلاشة أو مجلد متزامن مع السحابة)"
        If .Show Then
            CurrentDb.Execute "UPDATE Settings SET BackupFolder = " & SqlText(.SelectedItems(1)) & _
                              " WHERE SettingID = 1", dbFailOnError + dbSeeChanges
            LogAction "BACKUP_FOLDER", "Settings", "1", .SelectedItems(1)
        End If
    End With
    BackupRefreshList frm
End Sub

Public Sub DeveloperModeFromApp()
    ' Only the administrator role can bring back the Access interface (and the Shift key).
    If Not IsAdministrator() Then
        ShowWarning "وضع المطوّر لمدير النظام فقط."
        Exit Sub
    End If
    If Not AskYesNo("سيُعاد إظهار أدوات Access ويُسمح بمفتاح Shift عند الفتح. هل تريد المتابعة؟") Then Exit Sub
    LogAction "DEVELOPER_MODE"
    InstallDeveloperMode
End Sub
