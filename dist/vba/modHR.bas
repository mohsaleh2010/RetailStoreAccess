Attribute VB_Name = "modHR"
'==============================================================================
' modHR  -  Retail Store Management System
'
' Human resources (docs/124, module 14 of docs/69). The same rules live in Python (tools/hr_reference.py) and C#
' (RetailStore.Data/Services/HrService.cs).
'   The documents of an employee (EmployeeDocuments): iqama, identity, passport, work permit, health card, driving
'   licence or another one, with the issue and expiry dates. Expired = before today, near = within
'   Settings.HrAlertDays (qryEmployeeDocState); HrExpiringQuery adds the fixed-term contracts and the end of the
'   probation, and HrExpiryAlert offers its report once per session to who has HR.
'   The contracts (EmployeeContracts, sequence HRC-): DRAFT -> ActivateContract (ACTIVE: the contract active before
'   it ends the day before the new start, never before its own start - a renewal; the salary, the allowances, the
'   job title when written and the hire date when empty go to Employees, which the payroll reads) -> EndContract
'   (ENDED on a date with a reason). Only a draft is changed or deleted.
'   Attendance (Attendance): one row per employee and day, PRESENT with the check-in and check-out times, ABSENT or
'   LEAVE. On saving, the minutes are counted on whole seconds against Settings.HrWorkStart / HrWorkEnd:
'   worked, late (only above HrGraceMinutes), early leave and overtime. Every user checks himself in and out
'   (CheckInNow / CheckOutNow, frmMyAttendance) while Settings.HrSelfAttendance is on.
' Screens frmHR (accounting hub), frmAttendance, frmMyAttendance (dashboard header); reports HR_EXPIRING, HR_ATTENDANCE.
'==============================================================================
Option Compare Database
Option Explicit

Private Const MSG_HR_PERMISSION As String = "·Ì”  ·œÌﬂ ’·«ÕÌ… «·„Ê«—œ «·»‘—Ì…."
Private Const MSG_HR_EMPLOYEE As String = "«Œ — «·„ÊŸ›."

'------------------------------------------------------------------------------
' The rules
'------------------------------------------------------------------------------
Public Function HrTimeOk(ByVal t As Variant) As Boolean
    ' hh:mm, from 00:00 to 23:59.
    Dim s As String
    s = Trim$(Nz(t, ""))
    If Len(s) <> 5 Then Exit Function
    If Not (s Like "##:##") Then Exit Function
    If CInt(Left$(s, 2)) > 23 Then Exit Function
    If CInt(Mid$(s, 4, 2)) > 59 Then Exit Function
    HrTimeOk = True
End Function

Public Function HrTimeOn(ByVal WorkDay As Date, ByVal t As String) As Date
    HrTimeOn = DateValue(WorkDay) + TimeSerial(CInt(Left$(Trim$(t), 2)), CInt(Mid$(Trim$(t), 4, 2)), 0)
End Function

Public Function HrMinutes(ByVal FromTime As Date, ByVal ToTime As Date) As Long
    ' Whole minutes between two times, counted on whole seconds; 0 when ToTime is not after FromTime.
    If ToTime <= FromTime Then
        HrMinutes = 0
    Else
        HrMinutes = Int(DateDiff("s", FromTime, ToTime) / 60)
    End If
End Function

Public Function HrDateOf(ByVal v As Variant) As Variant
    ' A date typed in a box (or a Date), without its time; Null when empty or not a date.
    HrDateOf = Null
    If IsNull(v) Then Exit Function
    If VarType(v) = vbDate Then
        HrDateOf = DateValue(v)
    ElseIf IsNumeric(v) Then
        HrDateOf = DateValue(CDate(CDbl(v)))
    ElseIf IsDate(v) Then
        HrDateOf = DateValue(CDate(v))
    End If
End Function

Public Function HrTimeOf(ByVal v As Variant) As Variant
    ' A full date and time, or Null.
    HrTimeOf = Null
    If IsNull(v) Then Exit Function
    If VarType(v) = vbDate Then
        HrTimeOf = v
    ElseIf IsNumeric(v) Then
        HrTimeOf = CDate(CDbl(v))
    ElseIf IsDate(v) Then
        HrTimeOf = CDate(v)
    End If
End Function

Public Function HrIntIn(ByVal v As Variant, ByVal Low As Long, ByVal High As Long) As Boolean
    If Not IsNumeric(Nz(v, "")) Then Exit Function
    If CDbl(v) <> Int(CDbl(v)) Then Exit Function
    If CDbl(v) < Low Then Exit Function
    If CDbl(v) > High Then Exit Function
    HrIntIn = True
End Function

Public Function HrAmountOk(ByVal v As Variant) As Boolean
    If IsNull(v) Then
        HrAmountOk = True
    ElseIf Not IsNumeric(v) Then
        HrAmountOk = False
    Else
        HrAmountOk = CDbl(v) >= 0
    End If
End Function

Public Function HrEmployeeOk(ByVal EmployeeID As Variant) As Boolean
    If IsNull(EmployeeID) Then Exit Function
    If Not IsNumeric(EmployeeID) Then Exit Function
    HrEmployeeOk = Nz(DbValue("SELECT COUNT(*) FROM Employees WHERE EmployeeID = " & CLng(EmployeeID)), 0) > 0
End Function

Public Function HrActiveEmployee(ByVal EmployeeID As Long) As Boolean
    HrActiveEmployee = Nz(DbValue("SELECT COUNT(*) FROM Employees WHERE IsActive <> 0 AND EmployeeID = " & EmployeeID), 0) > 0
End Function

Public Function HrDocTypeOk(ByVal DocType As Variant) As Boolean
    Select Case Nz(DocType, "")
        Case "IQAMA", "NATIONAL_ID", "PASSPORT", "WORK_PERMIT", "HEALTH_CARD", "DRIVING", "OTHER"
            HrDocTypeOk = True
    End Select
End Function

Public Function HrSetting(ByVal FieldName As String, ByVal Fallback As Variant) As Variant
    HrSetting = Nz(SettingValue(FieldName), Fallback)
End Function

Public Function HrSelfOn() As Boolean
    HrSelfOn = CBool(HrSetting("HrSelfAttendance", True))
End Function

Public Function HrWorkTime(ByVal FieldName As String, ByVal Fallback As String) As String
    HrWorkTime = Trim$(HrSetting(FieldName, Fallback))
    If Not HrTimeOk(HrWorkTime) Then HrWorkTime = Fallback
End Function

Public Sub HrDayFigures(ByVal WorkDay As Date, ByVal CheckIn As Variant, ByVal CheckOut As Variant, ByRef Worked As Long, _
                        ByRef Late As Long, ByRef Early As Long, ByRef Overtime As Long)
    ' The minutes of a present day against the working day of the settings.
    Dim dayStart As Date, dayEnd As Date, grace As Long
    Worked = 0
    Late = 0
    Early = 0
    Overtime = 0
    If IsNull(CheckIn) Then Exit Sub
    dayStart = HrTimeOn(WorkDay, HrWorkTime("HrWorkStart", "08:00"))
    dayEnd = HrTimeOn(WorkDay, HrWorkTime("HrWorkEnd", "17:00"))
    grace = CLng(HrSetting("HrGraceMinutes", 15))
    Late = HrMinutes(dayStart, CheckIn)
    If Late <= grace Then Late = 0
    If IsNull(CheckOut) Then Exit Sub
    Worked = HrMinutes(CheckIn, CheckOut)
    Early = HrMinutes(CheckOut, dayEnd)
    Overtime = HrMinutes(dayEnd, CheckOut)
End Sub

Public Function HrRenewalEnd(ByVal OldStart As Date, ByVal NewStart As Date) As Date
    ' The day the contract active before a renewal ends: the day before the new start, never before its own start.
    HrRenewalEnd = DateAdd("d", -1, DateValue(NewStart))
    If HrRenewalEnd < DateValue(OldStart) Then HrRenewalEnd = DateValue(OldStart)
End Function

Private Function HrNullText(ByVal v As Variant, ByVal Size As Long) As Variant
    If Len(Trim$(Nz(v, ""))) = 0 Then
        HrNullText = Null
    Else
        HrNullText = Left$(Trim$(Nz(v, "")), Size)
    End If
End Function

'------------------------------------------------------------------------------
' The documents of an employee
'------------------------------------------------------------------------------
Public Function DocumentProblem(ByVal DocumentID As Long, ByVal EmployeeID As Variant, ByVal DocType As Variant, _
                                ByVal DocNumber As Variant, ByVal IssueDate As Variant, ByVal ExpiryDate As Variant) As String
    Dim issued As Variant, expires As Variant, reversed As Boolean
    issued = HrDateOf(IssueDate)
    expires = HrDateOf(ExpiryDate)
    If Not IsNull(issued) Then
        If Not IsNull(expires) Then reversed = (expires <= issued)
    End If
    If Not HasPermission("HR") Then
        DocumentProblem = "·Ì”  ·œÌﬂ ’·«ÕÌ… «·„Ê«—œ «·»‘—Ì…."
    ElseIf Not HrEmployeeOk(EmployeeID) Then
        DocumentProblem = "«Œ — «·„ÊŸ›."
    ElseIf Not HrDocTypeOk(DocType) Then
        DocumentProblem = "«Œ — ‰Ê⁄ «·ÊÀÌﬁ…."
    ElseIf Len(Trim$(Nz(DocNumber, ""))) = 0 Then
        DocumentProblem = "«ﬂ » —ﬁ„ «·ÊÀÌﬁ…."
    ElseIf reversed Then
        DocumentProblem = " «—ÌŒ «·«‰ Â«¡ »⁄œ  «—ÌŒ «·≈’œ«—."
    ElseIf Nz(DbValue("SELECT COUNT(*) FROM EmployeeDocuments WHERE EmployeeID = " & CLng(EmployeeID) & " AND DocType = " & _
                      SqlText(DocType) & " AND DocNumber = " & SqlText(Trim$(DocNumber)) & " AND DocumentID <> " & DocumentID), 0) > 0 Then
        DocumentProblem = "Â–Â «·ÊÀÌﬁ… „”Ã·… ··„ÊŸ› „‰ ﬁ»·."
    End If
End Function

Public Function SaveEmployeeDocument(ByVal DocumentID As Long, ByVal EmployeeID As Variant, ByVal DocType As Variant, _
                                     ByVal DocNumber As Variant, ByVal IssueDate As Variant, ByVal ExpiryDate As Variant, _
                                     ByVal IssuePlace As Variant, ByVal Notes As Variant, ByRef SavedID As Long) As String
    Dim rs As DAO.Recordset, before As Collection
    SavedID = 0
    SaveEmployeeDocument = DocumentProblem(DocumentID, EmployeeID, DocType, DocNumber, IssueDate, ExpiryDate)
    If Len(SaveEmployeeDocument) > 0 Then Exit Function
    If DocumentID > 0 Then
        Set rs = CurrentDb.OpenRecordset("SELECT * FROM EmployeeDocuments WHERE DocumentID = " & DocumentID, dbOpenDynaset, dbSeeChanges)
        If rs.EOF Then
            rs.Close
            DocumentID = 0
        Else
            Set before = AuditSnapshot("EmployeeDocuments", "DocumentID", DocumentID)
            rs.Edit
        End If
    End If
    If DocumentID = 0 Then
        Set rs = CurrentDb.OpenRecordset("EmployeeDocuments", dbOpenDynaset, dbAppendOnly + dbSeeChanges)
        rs.AddNew
    End If
    rs!EmployeeID = CLng(EmployeeID)
    rs!DocType = CStr(DocType)
    rs!DocNumber = Left$(Trim$(DocNumber), 30)
    rs!IssueDate = HrDateOf(IssueDate)
    rs!ExpiryDate = HrDateOf(ExpiryDate)
    rs!IssuePlace = HrNullText(IssuePlace, 50)
    rs!Notes = HrNullText(Notes, 255)
    rs.Update
    rs.Bookmark = rs.LastModified
    SavedID = rs!DocumentID
    rs.Close
    If DocumentID = 0 Then
        LogAction "HR_DOC_ADD", "EmployeeDocuments", CStr(SavedID), "Employee=" & EmployeeID & " " & DocType
    Else
        AuditEdited "HR_DOC_EDIT", "EmployeeDocuments", "DocumentID", SavedID, before
    End If
End Function

Public Function DeleteEmployeeDocument(ByVal DocumentID As Long) As String
    Dim auditBefore As Collection
    If Not HasPermission("HR") Then
        DeleteEmployeeDocument = "·Ì”  ·œÌﬂ ’·«ÕÌ… «·„Ê«—œ «·»‘—Ì…."
        Exit Function
    End If
    If Nz(DbValue("SELECT COUNT(*) FROM EmployeeDocuments WHERE DocumentID = " & DocumentID), 0) = 0 Then Exit Function
    Set auditBefore = AuditSnapshot("EmployeeDocuments", "DocumentID", DocumentID)
    CurrentDb.Execute "DELETE FROM EmployeeDocuments WHERE DocumentID = " & DocumentID, dbFailOnError + dbSeeChanges
    AuditDeleted "HR_DOC_DELETE", "EmployeeDocuments", DocumentID, auditBefore
End Function

'------------------------------------------------------------------------------
' Contracts
'------------------------------------------------------------------------------
Public Function ContractStatus(ByVal ContractID As Long) As String
    ContractStatus = Nz(DbValue("SELECT Status FROM EmployeeContracts WHERE ContractID = " & ContractID), "")
End Function

Public Function ContractProblem(ByVal EmployeeID As Variant, ByVal ContractType As Variant, ByVal StartDate As Variant, _
                                ByVal EndDate As Variant, ByVal ProbationDays As Variant, ByVal Basic As Variant, _
                                ByVal Housing As Variant, ByVal Transport As Variant, ByVal Other As Variant) As String
    Dim starts As Variant, ends As Variant, endOk As Boolean
    starts = HrDateOf(StartDate)
    ends = HrDateOf(EndDate)
    endOk = True
    If Nz(ContractType, "") = "FIXED" Then
        If IsNull(ends) Then
            endOk = False
        ElseIf Not IsNull(starts) Then
            endOk = (ends > starts)
        End If
    End If
    If Not HasPermission("HR") Then
        ContractProblem = "·Ì”  ·œÌﬂ ’·«ÕÌ… «·„Ê«—œ «·»‘—Ì…."
    ElseIf Not HrEmployeeOk(EmployeeID) Then
        ContractProblem = "«Œ — «·„ÊŸ›."
    ElseIf Nz(ContractType, "") <> "FIXED" And Nz(ContractType, "") <> "OPEN" Then
        ContractProblem = "«Œ — ‰Ê⁄ «·⁄ﬁœ („Õœœ «·„œ… √Ê €Ì— „Õœœ)."
    ElseIf IsNull(starts) Then
        ContractProblem = "«ﬂ »  «—ÌŒ »œ«Ì… «·⁄ﬁœ."
    ElseIf Not endOk Then
        ContractProblem = "«·⁄ﬁœ „Õœœ «·„œ…: «ﬂ »  «—ÌŒ ‰Â«Ì Â »⁄œ »œ«Ì Â."
    ElseIf Not HrIntIn(ProbationDays, 0, 365) Then
        ContractProblem = "› —… «· Ã—»… „‰ 0 ≈·Ï 365 ÌÊ„«."
    ElseIf Not (HrAmountOk(Basic) And HrAmountOk(Housing) And HrAmountOk(Transport) And HrAmountOk(Other)) Then
        ContractProblem = "„»«·€ «·—« » Ê«·»œ·«  ·«  ﬂÊ‰ ”«·»…."
    End If
End Function

Public Function SaveContract(ByVal ContractID As Long, ByVal EmployeeID As Variant, ByVal ContractType As Variant, _
                             ByVal StartDate As Variant, ByVal EndDate As Variant, ByVal ProbationDays As Variant, _
                             ByVal JobTitle As Variant, ByVal Basic As Variant, ByVal Housing As Variant, _
                             ByVal Transport As Variant, ByVal Other As Variant, ByVal Notes As Variant, _
                             ByRef SavedID As Long) As String
    ' A new draft (ContractID = 0) or a draft changed.
    Dim rs As DAO.Recordset
    SavedID = 0
    SaveContract = ContractProblem(EmployeeID, ContractType, StartDate, EndDate, ProbationDays, Basic, Housing, Transport, Other)
    If Len(SaveContract) = 0 And ContractID > 0 Then
        If ContractStatus(ContractID) <> "DRAFT" Then SaveContract = "«·⁄ﬁœ €Ì— „ÊÃÊœ √Ê ·Ì” „”Êœ…."
    End If
    If Len(SaveContract) > 0 Then Exit Function
    If ContractID = 0 Then
        Set rs = CurrentDb.OpenRecordset("EmployeeContracts", dbOpenDynaset, dbAppendOnly + dbSeeChanges)
        rs.AddNew
        rs!ContractNumber = NextNumber("HR_CONTRACT")
        rs!Status = "DRAFT"
        rs!RecordedBy = CurrentUserID()
    Else
        Set rs = CurrentDb.OpenRecordset("SELECT * FROM EmployeeContracts WHERE ContractID = " & ContractID, dbOpenDynaset, dbSeeChanges)
        rs.Edit
    End If
    rs!EmployeeID = CLng(EmployeeID)
    rs!ContractType = CStr(ContractType)
    rs!StartDate = HrDateOf(StartDate)
    If ContractType = "FIXED" Then
        rs!EndDate = HrDateOf(EndDate)
    Else
        rs!EndDate = Null
    End If
    rs!ProbationDays = CLng(ProbationDays)
    rs!JobTitle = HrNullText(JobTitle, 50)
    rs!BasicSalary = CCur(Nz(Basic, 0))
    rs!HousingAllowance = CCur(Nz(Housing, 0))
    rs!TransportAllowance = CCur(Nz(Transport, 0))
    rs!OtherAllowance = CCur(Nz(Other, 0))
    rs!Notes = HrNullText(Notes, 255)
    rs.Update
    rs.Bookmark = rs.LastModified
    SavedID = rs!ContractID
    rs.Close
    If ContractID = 0 Then
        LogAction "HR_CONTRACT_NEW", "EmployeeContracts", CStr(SavedID), "Employee=" & EmployeeID
    Else
        LogAction "HR_CONTRACT_EDIT", "EmployeeContracts", CStr(SavedID), "Employee=" & EmployeeID
    End If
End Function

Public Function ActivateProblem(ByVal ContractID As Long) As String
    If Not HasPermission("HR") Then
        ActivateProblem = "·Ì”  ·œÌﬂ ’·«ÕÌ… «·„Ê«—œ «·»‘—Ì…."
    ElseIf ContractStatus(ContractID) <> "DRAFT" Then
        ActivateProblem = "«·⁄ﬁœ €Ì— „ÊÃÊœ √Ê ·Ì” „”Êœ…."
    ElseIf Not HrActiveEmployee(Nz(DbValue("SELECT EmployeeID FROM EmployeeContracts WHERE ContractID = " & ContractID), 0)) Then
        ActivateProblem = "«·„ÊŸ› €Ì— ‰‘ÿ."
    ElseIf Nz(DbValue("SELECT COUNT(*) FROM EmployeeContracts WHERE ContractType = 'FIXED' AND EndDate < " & SqlDate(Date) & _
                      " AND ContractID = " & ContractID), 0) > 0 Then
        ActivateProblem = "«‰ Â  „œ… «·⁄ﬁœ° ›·« Ìı›⁄Û¯·."
    End If
End Function

Public Function ActivateContract(ByVal ContractID As Long) As String
    ' The draft becomes active: the contract active before it ends (a renewal), its pay goes to the employee.
    Dim db As DAO.Database, ws As DAO.Workspace, inTrans As Boolean, rs As DAO.Recordset, old As DAO.Recordset
    Dim emp As DAO.Recordset, empID As Long, startDay As Date, docNo As String
    ActivateContract = ActivateProblem(ContractID)
    If Len(ActivateContract) > 0 Then Exit Function
    On Error GoTo EH
    Set db = CurrentDb
    Set ws = DBEngine.Workspaces(0)
    ws.BeginTrans
    inTrans = True
    Set rs = db.OpenRecordset("SELECT * FROM EmployeeContracts WHERE ContractID = " & ContractID, dbOpenDynaset, dbSeeChanges)
    empID = rs!EmployeeID
    startDay = rs!StartDate
    docNo = rs!ContractNumber
    Set old = db.OpenRecordset("SELECT ContractID, StartDate, Status, EndedOn, EndReason FROM EmployeeContracts WHERE Status = 'ACTIVE' " & _
                               "AND EmployeeID = " & empID, dbOpenDynaset, dbSeeChanges)
    Do Until old.EOF
        old.Edit
        old!Status = "ENDED"
        old!EndedOn = HrRenewalEnd(old!StartDate, startDay)
        old!EndReason = Left$(" ÃœÌœ »«·⁄ﬁœ " & docNo, 100)
        old.Update
        old.MoveNext
    Loop
    old.Close
    rs.Edit
    rs!Status = "ACTIVE"
    rs!ActivatedAt = Now
    rs.Update
    Set emp = db.OpenRecordset("SELECT EmployeeID, JobTitle, BasicSalary, HousingAllowance, TransportAllowance, OtherAllowance, HireDate " & _
                               "FROM Employees WHERE EmployeeID = " & empID, dbOpenDynaset, dbSeeChanges)
    emp.Edit
    emp!BasicSalary = rs!BasicSalary
    emp!HousingAllowance = rs!HousingAllowance
    emp!TransportAllowance = rs!TransportAllowance
    emp!OtherAllowance = rs!OtherAllowance
    If Len(Nz(rs!JobTitle, "")) > 0 Then emp!JobTitle = rs!JobTitle
    If IsNull(emp!HireDate) Then emp!HireDate = startDay
    emp.Update
    emp.Close
    rs.Close
    ws.CommitTrans
    inTrans = False
    LogAction "HR_CONTRACT_ACTIVATE", "EmployeeContracts", docNo, "Employee=" & empID
    Exit Function
EH:
    ActivateContract = " ⁄–—  ›⁄Ì· «·⁄ﬁœ: " & Err.Description & " (" & Err.Number & ")"
    If inTrans Then ws.Rollback
End Function

Public Function EndProblem(ByVal ContractID As Long, ByVal EndedOn As Variant) As String
    Dim endDay As Variant
    endDay = HrDateOf(EndedOn)
    If Not HasPermission("HR") Then
        EndProblem = "·Ì”  ·œÌﬂ ’·«ÕÌ… «·„Ê«—œ «·»‘—Ì…."
    ElseIf ContractStatus(ContractID) <> "ACTIVE" Then
        EndProblem = "«·⁄ﬁœ ·Ì” ”«—Ì«."
    ElseIf IsNull(endDay) Then
        EndProblem = "«ﬂ »  «—ÌŒ ≈‰Â«¡ «·⁄ﬁœ."
    ElseIf endDay < DbValue("SELECT StartDate FROM EmployeeContracts WHERE ContractID = " & ContractID) Then
        EndProblem = " «—ÌŒ «·≈‰Â«¡ ·« ÌﬂÊ‰ ﬁ»· »œ«Ì… «·⁄ﬁœ."
    End If
End Function

Public Function EndContract(ByVal ContractID As Long, ByVal EndedOn As Variant, ByVal Reason As Variant) As String
    Dim rs As DAO.Recordset, before As Collection
    EndContract = EndProblem(ContractID, EndedOn)
    If Len(EndContract) > 0 Then Exit Function
    Set before = AuditSnapshot("EmployeeContracts", "ContractID", ContractID)
    Set rs = CurrentDb.OpenRecordset("SELECT ContractID, Status, EndedOn, EndReason FROM EmployeeContracts WHERE ContractID = " & _
                                     ContractID, dbOpenDynaset, dbSeeChanges)
    rs.Edit
    rs!Status = "ENDED"
    rs!EndedOn = HrDateOf(EndedOn)
    rs!EndReason = HrNullText(Reason, 100)
    rs.Update
    rs.Close
    AuditEdited "HR_CONTRACT_END", "EmployeeContracts", "ContractID", ContractID, before
End Function

Public Function DeleteContract(ByVal ContractID As Long) As String
    Dim auditBefore As Collection
    If Not HasPermission("HR") Then
        DeleteContract = "·Ì”  ·œÌﬂ ’·«ÕÌ… «·„Ê«—œ «·»‘—Ì…."
    ElseIf ContractStatus(ContractID) <> "DRAFT" Then
        DeleteContract = "ÌıÕ–› «·⁄ﬁœ «·„”Êœ… ›ﬁÿ."
    End If
    If Len(DeleteContract) > 0 Then Exit Function
    Set auditBefore = AuditSnapshot("EmployeeContracts", "ContractID", ContractID)
    CurrentDb.Execute "DELETE FROM EmployeeContracts WHERE ContractID = " & ContractID, dbFailOnError + dbSeeChanges
    AuditDeleted "HR_CONTRACT_DELETE", "EmployeeContracts", ContractID, auditBefore
End Function

'------------------------------------------------------------------------------
' Attendance
'------------------------------------------------------------------------------
Public Function HrTimesProblem(ByVal DayStatus As Variant, ByVal CheckIn As Variant, ByVal CheckOut As Variant) As String
    Dim timeIn As Variant, timeOut As Variant
    If Nz(DayStatus, "") <> "PRESENT" Then Exit Function
    timeIn = HrTimeOf(CheckIn)
    timeOut = HrTimeOf(CheckOut)
    If IsNull(timeIn) Then
        HrTimesProblem = "«ﬂ » Êﬁ  «·Õ÷Ê—."
    ElseIf IsNull(CheckOut) Then
        HrTimesProblem = ""
    ElseIf IsNull(timeOut) Then
        HrTimesProblem = "Êﬁ  «·«‰’—«› »⁄œ Êﬁ  «·Õ÷Ê—° ÊŒ·«· 24 ”«⁄… „‰Â."
    ElseIf timeOut <= timeIn Then
        HrTimesProblem = "Êﬁ  «·«‰’—«› »⁄œ Êﬁ  «·Õ÷Ê—° ÊŒ·«· 24 ”«⁄… „‰Â."
    ElseIf DateDiff("s", timeIn, timeOut) > 86400 Then
        HrTimesProblem = "Êﬁ  «·«‰’—«› »⁄œ Êﬁ  «·Õ÷Ê—° ÊŒ·«· 24 ”«⁄… „‰Â."
    End If
End Function

Public Function AttendanceProblem(ByVal EmployeeID As Variant, ByVal WorkDate As Variant, ByVal DayStatus As Variant, _
                                  ByVal CheckIn As Variant, ByVal CheckOut As Variant) As String
    If Not HasPermission("HR") Then
        AttendanceProblem = "·Ì”  ·œÌﬂ ’·«ÕÌ… «·„Ê«—œ «·»‘—Ì…."
    ElseIf Not HrEmployeeOk(EmployeeID) Then
        AttendanceProblem = "«Œ — «·„ÊŸ›."
    ElseIf IsNull(HrDateOf(WorkDate)) Then
        AttendanceProblem = "«ﬂ » «·ÌÊ„."
    Else
        Select Case Nz(DayStatus, "")
            Case "PRESENT", "ABSENT", "LEAVE"
                AttendanceProblem = HrTimesProblem(DayStatus, CheckIn, CheckOut)
            Case Else
                AttendanceProblem = "«Œ — Õ«·… «·ÌÊ„ (Õ«÷—° €«∆»° ≈Ã«“…)."
        End Select
    End If
End Function

Private Function WriteAttendance(ByVal EmployeeID As Long, ByVal WorkDay As Date, ByVal DayStatus As String, ByVal CheckIn As Variant, _
                                 ByVal CheckOut As Variant, ByVal Notes As Variant, ByVal Source As String) As Long
    ' The day of the employee (one row per day): added or replaced, its minutes counted again.
    Dim rs As DAO.Recordset, worked As Long, late As Long, early As Long, extra As Long
    Set rs = CurrentDb.OpenRecordset("SELECT * FROM Attendance WHERE EmployeeID = " & EmployeeID & " AND WorkDate = " & _
                                     SqlDate(DateValue(WorkDay)), dbOpenDynaset, dbSeeChanges)
    If rs.EOF Then
        rs.AddNew
        rs!EmployeeID = EmployeeID
        rs!WorkDate = DateValue(WorkDay)
    Else
        rs.Edit
    End If
    rs!Status = DayStatus
    If DayStatus = "PRESENT" Then
        HrDayFigures WorkDay, CheckIn, CheckOut, worked, late, early, extra
        rs!CheckIn = CheckIn
        rs!CheckOut = CheckOut
    Else
        rs!CheckIn = Null
        rs!CheckOut = Null
    End If
    rs!WorkedMinutes = worked
    rs!LateMinutes = late
    rs!EarlyMinutes = early
    rs!OvertimeMinutes = extra
    rs!Source = Source
    rs!Notes = HrNullText(Notes, 100)
    rs!RecordedBy = CurrentUserID()
    rs.Update
    rs.Bookmark = rs.LastModified
    WriteAttendance = rs!AttendanceID
    rs.Close
End Function

Public Function SaveAttendance(ByVal EmployeeID As Variant, ByVal WorkDate As Variant, ByVal DayStatus As Variant, _
                               ByVal CheckIn As Variant, ByVal CheckOut As Variant, ByVal Notes As Variant, ByRef SavedID As Long) As String
    SavedID = 0
    SaveAttendance = AttendanceProblem(EmployeeID, WorkDate, DayStatus, CheckIn, CheckOut)
    If Len(SaveAttendance) > 0 Then Exit Function
    SavedID = WriteAttendance(CLng(EmployeeID), HrDateOf(WorkDate), CStr(DayStatus), HrTimeOf(CheckIn), HrTimeOf(CheckOut), Notes, "MANUAL")
    LogAction "HR_ATTENDANCE", "Attendance", CStr(SavedID), "Employee=" & EmployeeID & " " & DayStatus
End Function

Public Function DeleteAttendance(ByVal AttendanceID As Long) As String
    Dim auditBefore As Collection
    If Not HasPermission("HR") Then
        DeleteAttendance = "·Ì”  ·œÌﬂ ’·«ÕÌ… «·„Ê«—œ «·»‘—Ì…."
        Exit Function
    End If
    If Nz(DbValue("SELECT COUNT(*) FROM Attendance WHERE AttendanceID = " & AttendanceID), 0) = 0 Then Exit Function
    Set auditBefore = AuditSnapshot("Attendance", "AttendanceID", AttendanceID)
    CurrentDb.Execute "DELETE FROM Attendance WHERE AttendanceID = " & AttendanceID, dbFailOnError + dbSeeChanges
    AuditDeleted "HR_ATTENDANCE_DELETE", "Attendance", AttendanceID, auditBefore
End Function

Public Function CheckInProblem(ByVal EmployeeID As Long) As String
    If Not HrSelfOn() Then
        CheckInProblem = " ”ÃÌ· «·Õ÷Ê— «·–« Ì €Ì— „›⁄¯·∫ Ì”Ã¯·Â „”ƒÊ· «·„Ê«—œ «·»‘—Ì…."
    ElseIf Not HrActiveEmployee(EmployeeID) Then
        CheckInProblem = "«Œ — «·„ÊŸ›."
    ElseIf Nz(DbValue("SELECT COUNT(*) FROM Attendance WHERE EmployeeID = " & EmployeeID & " AND WorkDate = " & _
                      SqlDate(Date)), 0) > 0 Then
        CheckInProblem = "”ıÃˆ¯· Õ÷Ê—ﬂ «·ÌÊ„ „‰ ﬁ»·."
    End If
End Function

Public Function CheckInNow(ByVal EmployeeID As Long) As String
    Dim id As Long
    CheckInNow = CheckInProblem(EmployeeID)
    If Len(CheckInNow) > 0 Then Exit Function
    id = WriteAttendance(EmployeeID, Date, "PRESENT", Now, Null, Null, "SELF")
    LogAction "HR_CHECK_IN", "Attendance", CStr(id), "Employee=" & EmployeeID
End Function

Public Function CheckOutProblem(ByVal EmployeeID As Long) As String
    Dim where As String
    where = " FROM Attendance WHERE EmployeeID = " & EmployeeID & " AND WorkDate = " & SqlDate(Date)
    If Not HrSelfOn() Then
        CheckOutProblem = " ”ÃÌ· «·Õ÷Ê— «·–« Ì €Ì— „›⁄¯·∫ Ì”Ã¯·Â „”ƒÊ· «·„Ê«—œ «·»‘—Ì…."
    ElseIf Not HrActiveEmployee(EmployeeID) Then
        CheckOutProblem = "«Œ — «·„ÊŸ›."
    ElseIf Nz(DbValue("SELECT COUNT(*)" & where & " AND CheckIn Is Not Null"), 0) = 0 Then
        CheckOutProblem = "·„ Ìı”ÃÛ¯· Õ÷Ê—ﬂ «·ÌÊ„."
    ElseIf Nz(DbValue("SELECT COUNT(*)" & where & " AND CheckOut Is Not Null"), 0) > 0 Then
        CheckOutProblem = "”ıÃˆ¯· «‰’—«›ﬂ «·ÌÊ„ „‰ ﬁ»·."
    End If
End Function

Public Function CheckOutNow(ByVal EmployeeID As Long) As String
    Dim id As Long, rs As DAO.Recordset, timeIn As Date, notes As Variant, src As String
    CheckOutNow = CheckOutProblem(EmployeeID)
    If Len(CheckOutNow) > 0 Then Exit Function
    Set rs = CurrentDb.OpenRecordset("SELECT CheckIn, Notes, Source FROM Attendance WHERE EmployeeID = " & EmployeeID & _
                                     " AND WorkDate = " & SqlDate(Date), dbOpenSnapshot)
    timeIn = rs!CheckIn
    notes = rs!Notes
    src = rs!Source
    rs.Close
    id = WriteAttendance(EmployeeID, Date, "PRESENT", timeIn, Now, notes, src)
    LogAction "HR_CHECK_OUT", "Attendance", CStr(id), "Employee=" & EmployeeID
End Function

Public Function HrSettingsProblem(ByVal WorkStart As Variant, ByVal WorkEnd As Variant, ByVal Grace As Variant, _
                                  ByVal AlertDays As Variant) As String
    If Not HasPermission("HR") Then
        HrSettingsProblem = "·Ì”  ·œÌﬂ ’·«ÕÌ… «·„Ê«—œ «·»‘—Ì…."
    ElseIf Not HrTimeOk(WorkStart) Then
        HrSettingsProblem = "«·Êﬁ  »«·’Ì€… ”«⁄…:œﬁÌﬁ…° „À· 08:30."
    ElseIf Not HrTimeOk(WorkEnd) Then
        HrSettingsProblem = "«·Êﬁ  »«·’Ì€… ”«⁄…:œﬁÌﬁ…° „À· 08:30."
    ElseIf Trim$(WorkEnd) <= Trim$(WorkStart) Then
        HrSettingsProblem = "‰Â«Ì… «·œÊ«„ »⁄œ »œ«Ì Â."
    ElseIf Not HrIntIn(Grace, 0, 240) Then
        HrSettingsProblem = "”„«Õ «· √ŒÌ— „‰ 0 ≈·Ï 240 œﬁÌﬁ…."
    ElseIf Not HrIntIn(AlertDays, 0, 365) Then
        HrSettingsProblem = "√Ì«„ «· ‰»ÌÂ „‰ 0 ≈·Ï 365 ÌÊ„«."
    End If
End Function

Public Function SaveHrSettings(ByVal WorkStart As Variant, ByVal WorkEnd As Variant, ByVal Grace As Variant, _
                               ByVal AlertDays As Variant, ByVal SelfOn As Boolean) As String
    Dim rs As DAO.Recordset, before As Collection
    SaveHrSettings = HrSettingsProblem(WorkStart, WorkEnd, Grace, AlertDays)
    If Len(SaveHrSettings) > 0 Then Exit Function
    Set before = AuditSnapshot("Settings", "SettingID", 1)
    Set rs = CurrentDb.OpenRecordset("SELECT SettingID, HrWorkStart, HrWorkEnd, HrGraceMinutes, HrAlertDays, HrSelfAttendance " & _
                                     "FROM Settings WHERE SettingID = 1", dbOpenDynaset, dbSeeChanges)
    rs.Edit
    rs!HrWorkStart = Trim$(WorkStart)
    rs!HrWorkEnd = Trim$(WorkEnd)
    rs!HrGraceMinutes = CLng(Grace)
    rs!HrAlertDays = CLng(AlertDays)
    rs!HrSelfAttendance = SelfOn
    rs.Update
    rs.Close
    AuditEdited "HR_SETTINGS", "Settings", "SettingID", 1, before
End Function

'------------------------------------------------------------------------------
' The alert
'------------------------------------------------------------------------------
Public Function HrExpiringCount() As Long
    HrExpiringCount = Nz(DbValue("SELECT COUNT(*) FROM HrExpiringQuery"), 0)
End Function

Public Function HrExpiryAlert() As Boolean
    ' Once per session, after the application opens, to who has HR: the documents and contracts expired or near.
    Dim n As Long
    On Error Resume Next
    If TempVars("HrAlertShown") = True Then Exit Function
    TempVars.Add "HrAlertShown", True
    If Not HasPermission("HR") Then Exit Function
    n = HrExpiringCount()
    On Error GoTo 0
    If n = 0 Then Exit Function
    HrExpiryAlert = True
    If AskYesNo(" ‰»ÌÂ «·„Ê«—œ «·»‘—Ì…: ÌÊÃœ " & n & " ÊÀÌﬁ… √Ê ⁄ﬁœ «‰ ÂÏ √Ê Ì‰ ÂÌ ﬁ—Ì»«." & vbCrLf & _
                "Â·  —Ìœ ⁄—÷  ﬁ—Ì— «·ÊÀ«∆ﬁ Ê«·⁄ﬁÊœ «·„‰ ÂÌ… Êﬁ—Ì»… «·«‰ Â«¡ø") Then
        OpenReportOrQuery "rptHrExpiring", "HrExpiringQuery", ""
    End If
End Function

'------------------------------------------------------------------------------
' Screen frmHR (OpenArgs = an employee id)
'------------------------------------------------------------------------------
Private Function HrMoney(ByVal Value As Variant) As String
    HrMoney = Format$(Nz(Value, 0), "#,##0.00")
End Function

Public Sub HrLoad(ByVal frm As Access.Form)
    Dim args As String
    Calendar = vbCalGreg
    frm!cboEmployee.RowSource = Tr("SELECT EmployeeID, EmployeeName FROM Employees WHERE IsActive <> 0 AND IsDeveloper = 0 " & _
                                   "ORDER BY EmployeeName")
    args = Nz(frm.OpenArgs, "")
    If IsNumeric(args) And Len(args) > 0 Then
        If CLng(args) > 0 Then frm!cboEmployee.Value = CLng(args)
    End If
    HrEmployeeChanged frm
End Sub

Public Sub HrEmployeeChanged(ByVal frm As Access.Form)
    Dim emp As Long, info As String, n As Long
    emp = Nz(frm!cboEmployee.Value, 0)
    frm!lstDocs.RowSource = Tr("SELECT DocumentID, DocTypeName AS [‰Ê⁄ «·ÊÀÌﬁ…], DocNumber AS [—ﬁ„ «·ÊÀÌﬁ…], " & _
        "Format(IssueDate, 'yyyy/mm/dd') AS [ «—ÌŒ «·≈’œ«—], Format(ExpiryDate, 'yyyy/mm/dd') AS [ «—ÌŒ «·«‰ Â«¡], " & _
        "DaysLeft AS [«·√Ì«„ «·»«ﬁÌ…], StateName AS [Õ«·… «·ÊÀÌﬁ…], Notes AS [„·«ÕŸ«  «·ÊÀÌﬁ…] FROM EmployeeDocQuery WHERE EmployeeID = " & emp & _
        " ORDER BY ExpiryDate")
    frm!lstContracts.RowSource = Tr("SELECT ContractID, ContractNumber AS [—ﬁ„ «·⁄ﬁœ], ContractTypeName AS [‰Ê⁄ «·⁄ﬁœ], " & _
        "Format(StartDate, 'yyyy/mm/dd') AS [»œ«Ì… «·⁄ﬁœ], Format(EndDate, 'yyyy/mm/dd') AS [‰Â«Ì… «·⁄ﬁœ], " & _
        "ProbationDays AS [«· Ã—»…], JobTitle AS [«·„”„Ï «·ÊŸÌ›Ì], TotalSalary AS [≈Ã„«·Ì «·—« »], StatusName AS [Õ«·… «·⁄ﬁœ], " & _
        "EndReason AS [”»» «·≈‰Â«¡] FROM ContractListQuery WHERE EmployeeID = " & emp & " ORDER BY ContractID DESC")
    If emp = 0 Then
        info = "«Œ — «·„ÊŸ› ·⁄—÷ ÊÀ«∆ﬁÂ Ê⁄ﬁÊœÂ"
    Else
        info = Nz(DbValue("SELECT JobTitle FROM Employees WHERE EmployeeID = " & emp), "") & "   «· ⁄ÌÌ‰ " & _
               Format$(Nz(DbValue("SELECT HireDate FROM Employees WHERE EmployeeID = " & emp), ""), "yyyy/mm/dd") & _
               "   «·—« » «·√”«”Ì " & HrMoney(DbValue("SELECT BasicSalary FROM Employees WHERE EmployeeID = " & emp)) & " " & CurrencyWord()
    End If
    frm!lblEmpInfo.Caption = Tr(info)
    n = HrExpiringCount()
    If n = 0 Then
        frm!lblAlert.Caption = Tr(" ")
    Else
        frm!lblAlert.Caption = Tr(" ‰»ÌÂ: " & n & " ÊÀÌﬁ… √Ê ⁄ﬁœ «‰ ÂÏ √Ê Ì‰ ÂÌ Œ·«· " & HrSetting("HrAlertDays", 30) & " ÌÊ„«")
    End If
    HrDocNew frm
    HrContractNew frm
End Sub

Public Sub HrDocNew(ByVal frm As Access.Form)
    frm!lstDocs.Value = Null
    frm!cboDocType.Value = Null
    frm!txtDocNumber.Value = Null
    frm!txtIssueDate.Value = Null
    frm!txtExpiryDate.Value = Null
    frm!txtIssuePlace.Value = Null
    frm!txtDocNotes.Value = Null
End Sub

Public Sub HrDocPick(ByVal frm As Access.Form)
    Dim rs As DAO.Recordset
    If IsNull(frm!lstDocs.Value) Then Exit Sub
    Set rs = CurrentDb.OpenRecordset("SELECT * FROM EmployeeDocuments WHERE DocumentID = " & frm!lstDocs.Value, dbOpenSnapshot)
    If Not rs.EOF Then
        frm!cboDocType.Value = rs!DocType
        frm!txtDocNumber.Value = rs!DocNumber
        frm!txtIssueDate.Value = rs!IssueDate
        frm!txtExpiryDate.Value = rs!ExpiryDate
        frm!txtIssuePlace.Value = rs!IssuePlace
        frm!txtDocNotes.Value = rs!Notes
    End If
    rs.Close
End Sub

Public Sub HrDocSave(ByVal frm As Access.Form)
    Dim msg As String, id As Long
    msg = SaveEmployeeDocument(Nz(frm!lstDocs.Value, 0), frm!cboEmployee.Value, frm!cboDocType.Value, frm!txtDocNumber.Value, _
                               frm!txtIssueDate.Value, frm!txtExpiryDate.Value, frm!txtIssuePlace.Value, frm!txtDocNotes.Value, id)
    If Len(msg) > 0 Then
        ShowWarning msg
        Exit Sub
    End If
    HrEmployeeChanged frm
End Sub

Public Sub HrDocDelete(ByVal frm As Access.Form)
    Dim msg As String
    If IsNull(frm!lstDocs.Value) Then
        ShowWarning "«Œ — ÊÀÌﬁ… „‰ «·ﬁ«∆„…."
        Exit Sub
    End If
    If Not AskYesNo("Õ–› «·ÊÀÌﬁ… «·„Œ «—…ø") Then Exit Sub
    msg = DeleteEmployeeDocument(frm!lstDocs.Value)
    If Len(msg) > 0 Then ShowWarning msg
    HrEmployeeChanged frm
End Sub

Public Sub HrContractNew(ByVal frm As Access.Form)
    frm!lstContracts.Value = Null
    frm!cboContractType.Value = "FIXED"
    frm!txtStartDate.Value = Date
    frm!txtEndDate.Value = Null
    frm!txtProbation.Value = 90
    frm!txtJobTitle.Value = Null
    frm!txtBasic.Value = 0
    frm!txtHousing.Value = 0
    frm!txtTransport.Value = 0
    frm!txtOther.Value = 0
    frm!txtContractNotes.Value = Null
    frm!txtEndedOn.Value = Null
    frm!txtEndReason.Value = Null
End Sub

Public Sub HrContractPick(ByVal frm As Access.Form)
    Dim rs As DAO.Recordset
    If IsNull(frm!lstContracts.Value) Then Exit Sub
    Set rs = CurrentDb.OpenRecordset("SELECT * FROM EmployeeContracts WHERE ContractID = " & frm!lstContracts.Value, dbOpenSnapshot)
    If Not rs.EOF Then
        frm!cboContractType.Value = rs!ContractType
        frm!txtStartDate.Value = rs!StartDate
        frm!txtEndDate.Value = rs!EndDate
        frm!txtProbation.Value = rs!ProbationDays
        frm!txtJobTitle.Value = rs!JobTitle
        frm!txtBasic.Value = rs!BasicSalary
        frm!txtHousing.Value = rs!HousingAllowance
        frm!txtTransport.Value = rs!TransportAllowance
        frm!txtOther.Value = rs!OtherAllowance
        frm!txtContractNotes.Value = rs!Notes
        frm!txtEndedOn.Value = rs!EndedOn
        frm!txtEndReason.Value = rs!EndReason
    End If
    rs.Close
End Sub

Public Sub HrContractSave(ByVal frm As Access.Form)
    Dim msg As String, id As Long
    msg = SaveContract(Nz(frm!lstContracts.Value, 0), frm!cboEmployee.Value, frm!cboContractType.Value, frm!txtStartDate.Value, _
                       frm!txtEndDate.Value, frm!txtProbation.Value, frm!txtJobTitle.Value, frm!txtBasic.Value, frm!txtHousing.Value, _
                       frm!txtTransport.Value, frm!txtOther.Value, frm!txtContractNotes.Value, id)
    If Len(msg) > 0 Then
        ShowWarning msg
        Exit Sub
    End If
    HrEmployeeChanged frm
    frm!lstContracts.Value = id
    HrContractPick frm
End Sub

Public Sub HrContractActivate(ByVal frm As Access.Form)
    Dim msg As String, id As Long
    If IsNull(frm!lstContracts.Value) Then
        ShowWarning "«Œ — ⁄ﬁœ« „‰ «·ﬁ«∆„…."
        Exit Sub
    End If
    id = frm!lstContracts.Value
    If Not AskYesNo(" ›⁄Ì· «·⁄ﬁœ: Ì‰ ÂÌ «·⁄ﬁœ «·”«—Ì ﬁ»·Â° ÊÌı‰ﬁ· —« »Â Ê»œ·« Â ≈·Ï »Ì«‰«  «·„ÊŸ›ø") Then Exit Sub
    msg = ActivateContract(id)
    If Len(msg) > 0 Then
        ShowWarning msg
        Exit Sub
    End If
    ShowInfo "›ı⁄ˆ¯· «·⁄ﬁœ Ê‰ıﬁ· —« »Â ≈·Ï »Ì«‰«  «·„ÊŸ›."
    HrEmployeeChanged frm
End Sub

Public Sub HrContractEnd(ByVal frm As Access.Form)
    Dim msg As String
    If IsNull(frm!lstContracts.Value) Then
        ShowWarning "«Œ — ⁄ﬁœ« „‰ «·ﬁ«∆„…."
        Exit Sub
    End If
    If IsNull(frm!txtEndedOn.Value) Then frm!txtEndedOn.Value = Date
    If Not AskYesNo("≈‰Â«¡ «·⁄ﬁœ «·„Œ «— » «—ÌŒ " & Format$(frm!txtEndedOn.Value, "yyyy/mm/dd") & "ø") Then Exit Sub
    msg = EndContract(frm!lstContracts.Value, frm!txtEndedOn.Value, frm!txtEndReason.Value)
    If Len(msg) > 0 Then
        ShowWarning msg
        Exit Sub
    End If
    HrEmployeeChanged frm
End Sub

Public Sub HrContractDelete(ByVal frm As Access.Form)
    Dim msg As String
    If IsNull(frm!lstContracts.Value) Then
        ShowWarning "«Œ — ⁄ﬁœ« „‰ «·ﬁ«∆„…."
        Exit Sub
    End If
    If Not AskYesNo("Õ–› „”Êœ… «·⁄ﬁœ «·„Œ «—ø") Then Exit Sub
    msg = DeleteContract(frm!lstContracts.Value)
    If Len(msg) > 0 Then
        ShowWarning msg
        Exit Sub
    End If
    HrEmployeeChanged frm
End Sub

'------------------------------------------------------------------------------
' Screen frmAttendance (OpenArgs = an employee id)
'------------------------------------------------------------------------------
Public Sub AttendanceLoad(ByVal frm As Access.Form)
    Dim args As String
    Calendar = vbCalGreg
    frm!cboEmployee.RowSource = Tr("SELECT EmployeeID, EmployeeName FROM Employees WHERE IsActive <> 0 AND IsDeveloper = 0 " & _
                                   "ORDER BY EmployeeName")
    args = Nz(frm.OpenArgs, "")
    If IsNumeric(args) And Len(args) > 0 Then
        If CLng(args) > 0 Then frm!cboEmployee.Value = CLng(args)
    End If
    frm!txtFrom.Value = DateSerial(Year(Date), Month(Date), 1)
    frm!txtTo.Value = Date
    frm!txtWorkStart.Value = HrWorkTime("HrWorkStart", "08:00")
    frm!txtWorkEnd.Value = HrWorkTime("HrWorkEnd", "17:00")
    frm!txtGrace.Value = HrSetting("HrGraceMinutes", 15)
    frm!txtAlertDays.Value = HrSetting("HrAlertDays", 30)
    frm!chkSelf.Value = HrSelfOn()
    AttendanceRefresh frm
End Sub

Public Sub AttendanceRefresh(ByVal frm As Access.Form)
    Dim where As String, fromDay As Variant, toDay As Variant
    fromDay = HrDateOf(frm!txtFrom.Value)
    toDay = HrDateOf(frm!txtTo.Value)
    where = " WHERE 1 = 1"
    If Not IsNull(frm!cboEmployee.Value) Then where = where & " AND EmployeeID = " & CLng(frm!cboEmployee.Value)
    If Not IsNull(fromDay) Then where = where & " AND WorkDate >= " & SqlDate(fromDay)
    If Not IsNull(toDay) Then where = where & " AND WorkDate <= " & SqlDate(toDay)
    frm!lstDays.RowSource = Tr("SELECT AttendanceID, EmployeeName AS [«·„ÊŸ›], Format(WorkDate, 'yyyy/mm/dd') AS [«·ÌÊ„], " & _
        "StatusName AS [Õ«·… «·ÌÊ„], Format(CheckIn, 'hh:nn') AS [«·Õ÷Ê—], Format(CheckOut, 'hh:nn') AS [«·«‰’—«›], " & _
        "WorkedMinutes AS [œﬁ«∆ﬁ «·⁄„·], LateMinutes AS [œﬁ«∆ﬁ «· √ŒÌ—], EarlyMinutes AS [œﬁ«∆ﬁ «·„»ﬂ—], " & _
        "OvertimeMinutes AS [œﬁ«∆ﬁ «·≈÷«›Ì], SourceName AS [”Ã¯·Â] FROM AttendanceListQuery") & where & " ORDER BY WorkDate DESC, EmployeeName"
    frm!lblSummary.Caption = Tr("√Ì«„ «·Õ÷Ê— " & Nz(DbValue("SELECT COUNT(*) FROM AttendanceListQuery" & where & " AND Status = 'PRESENT'"), 0) & _
        "   «·€Ì«» " & Nz(DbValue("SELECT COUNT(*) FROM AttendanceListQuery" & where & " AND Status = 'ABSENT'"), 0) & _
        "   «·≈Ã«“«  " & Nz(DbValue("SELECT COUNT(*) FROM AttendanceListQuery" & where & " AND Status = 'LEAVE'"), 0) & _
        "   œﬁ«∆ﬁ «· √ŒÌ— " & Nz(DbValue("SELECT Sum(LateMinutes) FROM AttendanceListQuery" & where), 0) & _
        "   œﬁ«∆ﬁ «·≈÷«›Ì " & Nz(DbValue("SELECT Sum(OvertimeMinutes) FROM AttendanceListQuery" & where), 0))
    AttendanceNew frm
End Sub

Public Sub AttendanceNew(ByVal frm As Access.Form)
    frm!lstDays.Value = Null
    frm!txtWorkDate.Value = Date
    frm!cboStatus.Value = "PRESENT"
    frm!txtCheckIn.Value = Null
    frm!txtCheckOut.Value = Null
    frm!txtNotes.Value = Null
End Sub

Public Sub AttendancePick(ByVal frm As Access.Form)
    Dim rs As DAO.Recordset
    If IsNull(frm!lstDays.Value) Then Exit Sub
    Set rs = CurrentDb.OpenRecordset("SELECT * FROM Attendance WHERE AttendanceID = " & frm!lstDays.Value, dbOpenSnapshot)
    If Not rs.EOF Then
        frm!cboEmployee.Value = rs!EmployeeID
        frm!txtWorkDate.Value = rs!WorkDate
        frm!cboStatus.Value = rs!Status
        If IsNull(rs!CheckIn) Then
            frm!txtCheckIn.Value = Null
        Else
            frm!txtCheckIn.Value = Format$(rs!CheckIn, "hh:nn")
        End If
        If IsNull(rs!CheckOut) Then
            frm!txtCheckOut.Value = Null
        Else
            frm!txtCheckOut.Value = Format$(rs!CheckOut, "hh:nn")
        End If
        frm!txtNotes.Value = rs!Notes
    End If
    rs.Close
End Sub

Private Function AttendanceTimeBox(ByVal WorkDay As Variant, ByVal Typed As Variant, ByRef Result As Variant) As Boolean
    ' A time typed hh:mm on the day; True when empty or valid.
    Result = Null
    If Len(Trim$(Nz(Typed, ""))) = 0 Then
        AttendanceTimeBox = True
    ElseIf Not HrTimeOk(Typed) Then
        AttendanceTimeBox = False
    ElseIf IsNull(WorkDay) Then
        AttendanceTimeBox = True
    Else
        Result = HrTimeOn(WorkDay, CStr(Typed))
        AttendanceTimeBox = True
    End If
End Function

Public Sub AttendanceSave(ByVal frm As Access.Form)
    Dim msg As String, id As Long, workDay As Variant, timeIn As Variant, timeOut As Variant
    workDay = HrDateOf(frm!txtWorkDate.Value)
    If Not AttendanceTimeBox(workDay, frm!txtCheckIn.Value, timeIn) Then
        ShowWarning "«·Êﬁ  »«·’Ì€… ”«⁄…:œﬁÌﬁ…° „À· 08:30."
        Exit Sub
    End If
    If Not AttendanceTimeBox(workDay, frm!txtCheckOut.Value, timeOut) Then
        ShowWarning "«·Êﬁ  »«·’Ì€… ”«⁄…:œﬁÌﬁ…° „À· 08:30."
        Exit Sub
    End If
    If Not IsNull(timeIn) Then
        If Not IsNull(timeOut) Then
            If timeOut <= timeIn Then timeOut = DateAdd("d", 1, timeOut)      ' a night shift ends the next day
        End If
    End If
    msg = SaveAttendance(frm!cboEmployee.Value, workDay, frm!cboStatus.Value, timeIn, timeOut, frm!txtNotes.Value, id)
    If Len(msg) > 0 Then
        ShowWarning msg
        Exit Sub
    End If
    AttendanceRefresh frm
End Sub

Public Sub AttendanceDelete(ByVal frm As Access.Form)
    Dim msg As String
    If IsNull(frm!lstDays.Value) Then
        ShowWarning "«Œ — ÌÊ„« „‰ «·ﬁ«∆„…."
        Exit Sub
    End If
    If Not AskYesNo("Õ–› «·ÌÊ„ «·„Œ «— „‰ «·Õ÷Ê—ø") Then Exit Sub
    msg = DeleteAttendance(frm!lstDays.Value)
    If Len(msg) > 0 Then ShowWarning msg
    AttendanceRefresh frm
End Sub

Public Sub AttendanceSaveSettings(ByVal frm As Access.Form)
    Dim msg As String
    msg = SaveHrSettings(frm!txtWorkStart.Value, frm!txtWorkEnd.Value, frm!txtGrace.Value, frm!txtAlertDays.Value, _
                         Nz(frm!chkSelf.Value, False))
    If Len(msg) > 0 Then
        ShowWarning msg
        Exit Sub
    End If
    ShowInfo "Õı›Ÿ  ≈⁄œ«œ«  «·œÊ«„ Ê«· ‰»ÌÂ."
End Sub

'------------------------------------------------------------------------------
' Screen frmMyAttendance: the user himself
'------------------------------------------------------------------------------
Public Sub MyAttendanceLoad(ByVal frm As Access.Form)
    Dim rs As DAO.Recordset, info As String, me_ As Long
    Calendar = vbCalGreg
    me_ = CurrentUserID()
    Set rs = CurrentDb.OpenRecordset("SELECT CheckIn, CheckOut, Status FROM Attendance WHERE EmployeeID = " & me_ & _
                                     " AND WorkDate = " & SqlDate(Date), dbOpenSnapshot)
    If rs.EOF Then
        info = "·„  ”Ã¯· Õ÷Ê—ﬂ «·ÌÊ„"
    ElseIf IsNull(rs!CheckIn) Then
        info = "ÌÊ„ﬂ „”Ã· »·« Õ÷Ê—"
    ElseIf IsNull(rs!CheckOut) Then
        info = "Õ÷Ê—ﬂ «·ÌÊ„ " & Format$(rs!CheckIn, "hh:nn")
    Else
        info = "Õ÷Ê—ﬂ «·ÌÊ„ " & Format$(rs!CheckIn, "hh:nn") & "   «‰’—«›ﬂ " & Format$(rs!CheckOut, "hh:nn")
    End If
    rs.Close
    frm!lblToday.Caption = Tr(info)
    frm!lstMyDays.RowSource = Tr("SELECT TOP 31 Format(WorkDate, 'yyyy/mm/dd') AS [«·ÌÊ„], StatusName AS [Õ«·… «·ÌÊ„], " & _
        "Format(CheckIn, 'hh:nn') AS [«·Õ÷Ê—], Format(CheckOut, 'hh:nn') AS [«·«‰’—«›], LateMinutes AS [œﬁ«∆ﬁ «· √ŒÌ—], " & _
        "OvertimeMinutes AS [œﬁ«∆ﬁ «·≈÷«›Ì] FROM AttendanceListQuery WHERE EmployeeID = " & me_ & " ORDER BY WorkDate DESC")
End Sub

Public Sub MyAttendanceIn(ByVal frm As Access.Form)
    Dim msg As String
    msg = CheckInNow(CurrentUserID())
    If Len(msg) > 0 Then
        ShowWarning msg
        Exit Sub
    End If
    MyAttendanceLoad frm
End Sub

Public Sub MyAttendanceOut(ByVal frm As Access.Form)
    Dim msg As String
    msg = CheckOutNow(CurrentUserID())
    If Len(msg) > 0 Then
        ShowWarning msg
        Exit Sub
    End If
    MyAttendanceLoad frm
End Sub

'------------------------------------------------------------------------------
' In-Access test (RunAllTests): inside a transaction that is rolled back
'------------------------------------------------------------------------------
Private Sub CheckHr(ByVal ok As Boolean, ByVal Title As String, ByRef passed As Long, ByRef failed As Long, ByRef Report As String)
    If ok Then
        passed = passed + 1
        Debug.Print "[OK] " & Title
    Else
        failed = failed + 1
        Report = Report & "- " & Title & vbCrLf
        Debug.Print "[X]  " & Title
    End If
End Sub

Public Function TestHR() As Boolean
    Dim ws As DAO.Workspace, inTrans As Boolean, passed As Long, failed As Long, Report As String, msg As String
    Dim emp As Long, docID As Long, c1 As Long, c2 As Long, dayID As Long, worked As Long, late As Long, early As Long, extra As Long
    Dim d As Date
    Calendar = vbCalGreg
    EnsureTestUser
    g_SilentMode = True
    Debug.Print "=== TestHR  " & Format$(Now, "yyyy-mm-dd hh:nn:ss") & " ==="
    On Error GoTo EH
    CheckHr HrTimeOk("08:30") And Not HrTimeOk("24:00") And Not HrTimeOk("8:30"), "’Ì€… «·Êﬁ ", passed, failed, Report
    CheckHr HrMinutes(DateSerial(2026, 1, 1) + TimeSerial(8, 0, 0), DateSerial(2026, 1, 1) + TimeSerial(8, 20, 59)) = 20 And HrMinutes(DateSerial(2026, 1, 1) + TimeSerial(9, 0, 0), DateSerial(2026, 1, 1) + TimeSerial(8, 0, 0)) = 0, _
            "«·œﬁ«∆ﬁ ⁄·Ï «·ÀÊ«‰Ì «·ﬂ«„·…", passed, failed, Report
    CheckHr HrRenewalEnd(DateSerial(2026, 1, 1), DateSerial(2026, 6, 1)) = DateSerial(2026, 5, 31) And HrRenewalEnd(DateSerial(2026, 6, 1), DateSerial(2026, 6, 1)) = DateSerial(2026, 6, 1), _
            "‰Â«Ì… «·⁄ﬁœ «·”«»ﬁ ⁄‰œ «· ÃœÌœ", passed, failed, Report

    Set ws = DBEngine.Workspaces(0)
    ws.BeginTrans
    inTrans = True
    msg = SaveHrSettings("08:00", "17:00", 15, 30, True)
    CheckHr Len(msg) = 0, "Õ›Ÿ ≈⁄œ«œ«  «·œÊ«„ " & msg, passed, failed, Report
    CurrentDb.Execute "INSERT INTO Employees (EmployeeName, Username, RoleID, IsActive) VALUES ('TEST „ÊŸ›', 'test_hr_emp', 3, True)", _
                      dbFailOnError + dbSeeChanges
    emp = DbValue("SELECT EmployeeID FROM Employees WHERE Username = 'test_hr_emp'")
    ' documents
    CheckHr Len(SaveEmployeeDocument(0, emp, "IQAMA", "", Null, Null, Null, Null, docID)) > 0, "—ﬁ„ «·ÊÀÌﬁ… ·«“„", passed, failed, Report
    CheckHr Len(SaveEmployeeDocument(0, emp, "IQAMA", "2400", Date, Date - 1, Null, Null, docID)) > 0, "«·«‰ Â«¡ »⁄œ «·≈’œ«—", _
            passed, failed, Report
    msg = SaveEmployeeDocument(0, emp, "IQAMA", "2400", Date - 300, Date + 10, "«·—Ì«÷", Null, docID)
    CheckHr Len(msg) = 0 And docID > 0, "Õ›Ÿ «·≈ﬁ«„… " & msg, passed, failed, Report
    CheckHr Len(SaveEmployeeDocument(0, emp, "IQAMA", "2400", Null, Null, Null, Null, c1)) > 0, "«·ÊÀÌﬁ… ·«   ﬂ——", passed, failed, Report
    CheckHr Nz(DbValue("SELECT ExpiryState FROM qryEmployeeDocState WHERE DocumentID = " & docID), "") = "NEAR", _
            "«·≈ﬁ«„… ﬁ—» «·«‰ Â«¡", passed, failed, Report
    CheckHr Nz(DbValue("SELECT COUNT(*) FROM HrExpiringQuery WHERE EmployeeID = " & emp), 0) = 1, " ‰»ÌÂ «·«‰ Â«¡", passed, failed, Report
    ' contracts
    CheckHr Len(SaveContract(0, emp, "FIXED", Date, Null, 90, Null, 1000, 0, 0, 0, Null, c1)) > 0, "«·⁄ﬁœ «·„Õœœ ·Â ‰Â«Ì…", _
            passed, failed, Report
    msg = SaveContract(0, emp, "FIXED", Date - 400, Date - 40, 90, "»«∆⁄", 3000, 750, 300, 0, Null, c1)
    CheckHr Len(msg) = 0 And ContractStatus(c1) = "DRAFT", "„”Êœ… «·⁄ﬁœ " & msg, passed, failed, Report
    CheckHr Len(ActivateContract(c1)) > 0, "«·⁄ﬁœ «·„‰ ÂÌ… „œ Â ·« Ìı›⁄Û¯·", passed, failed, Report
    CurrentDb.Execute "UPDATE EmployeeContracts SET EndDate = " & SqlDate(Date + 20) & " WHERE ContractID = " & c1, dbFailOnError + dbSeeChanges
    msg = ActivateContract(c1)
    CheckHr Len(msg) = 0 And ContractStatus(c1) = "ACTIVE" And DbValue("SELECT BasicSalary FROM Employees WHERE EmployeeID = " & emp) = 3000 _
            And DbValue("SELECT HireDate FROM Employees WHERE EmployeeID = " & emp) = Date - 400, "«· ›⁄Ì· Ì‰ﬁ· «·—« » " & msg, _
            passed, failed, Report
    msg = SaveContract(0, emp, "OPEN", Date + 21, Null, 0, Null, 3500, 875, 300, 0, Null, c2)
    If Len(msg) = 0 Then msg = ActivateContract(c2)
    CheckHr Len(msg) = 0 And ContractStatus(c1) = "ENDED" And DbValue("SELECT EndedOn FROM EmployeeContracts WHERE ContractID = " & c1) = _
            Date + 20 And DbValue("SELECT BasicSalary FROM Employees WHERE EmployeeID = " & emp) = 3500, "«· ÃœÌœ Ì‰ÂÌ «·⁄ﬁœ «·”«»ﬁ " & msg, _
            passed, failed, Report
    CheckHr Len(DeleteContract(c2)) > 0, "«·⁄ﬁœ «·”«—Ì ·« ÌıÕ–›", passed, failed, Report
    CheckHr Len(EndContract(c2, Date, "")) > 0, "«·≈‰Â«¡ ·« Ì”»ﬁ «·»œ«Ì…", passed, failed, Report
    msg = EndContract(c2, Date + 30, "«” ﬁ«·…")
    CheckHr Len(msg) = 0 And ContractStatus(c2) = "ENDED", "≈‰Â«¡ «·⁄ﬁœ " & msg, passed, failed, Report
    ' attendance
    d = Date - 1
    HrDayFigures d, d + TimeSerial(8, 20, 0), d + TimeSerial(16, 30, 0), worked, late, early, extra
    CheckHr worked = 490 And late = 20 And early = 30 And extra = 0, "œﬁ«∆ﬁ «·ÌÊ„", passed, failed, Report
    HrDayFigures d, d + TimeSerial(8, 10, 0), d + TimeSerial(18, 0, 0), worked, late, early, extra
    CheckHr late = 0 And extra = 60, "”„«Õ «· √ŒÌ— Ê«·≈÷«›Ì", passed, failed, Report
    CheckHr Len(SaveAttendance(emp, d, "PRESENT", Null, Null, Null, dayID)) > 0, "Êﬁ  «·Õ÷Ê— ·«“„", passed, failed, Report
    CheckHr Len(SaveAttendance(emp, d, "PRESENT", d + TimeSerial(17, 0, 0), d + TimeSerial(8, 0, 0), Null, dayID)) > 0, "«·«‰’—«› »⁄œ «·Õ÷Ê—", _
            passed, failed, Report
    msg = SaveAttendance(emp, d, "PRESENT", d + TimeSerial(8, 20, 0), d + TimeSerial(16, 30, 0), Null, dayID)
    CheckHr Len(msg) = 0 And DbValue("SELECT LateMinutes FROM Attendance WHERE AttendanceID = " & dayID) = 20, "Õ›Ÿ «·ÌÊ„ " & msg, _
            passed, failed, Report
    msg = SaveAttendance(emp, d, "ABSENT", Null, Null, Null, c1)
    CheckHr Len(msg) = 0 And c1 = dayID And Nz(DbValue("SELECT WorkedMinutes FROM Attendance WHERE AttendanceID = " & dayID), 1) = 0, _
            "«·ÌÊ„ Ìı” »œ· ·« Ì ﬂ—— " & msg, passed, failed, Report
    msg = CheckInNow(emp)
    CheckHr Len(msg) = 0 And Len(CheckInNow(emp)) > 0, "«·Õ÷Ê— «·–« Ì „—… Ê«Õœ… " & msg, passed, failed, Report
    msg = CheckOutNow(emp)
    CheckHr Len(msg) = 0 And Len(CheckOutNow(emp)) > 0, "«·«‰’—«› «·–« Ì „—… Ê«Õœ… " & msg, passed, failed, Report
    CheckHr Len(SaveHrSettings("17:00", "08:00", 15, 30, True)) > 0, "‰Â«Ì… «·œÊ«„ »⁄œ »œ«Ì Â", passed, failed, Report
    msg = DeleteAttendance(dayID)
    CheckHr Len(msg) = 0 And Nz(DbValue("SELECT COUNT(*) FROM Attendance WHERE AttendanceID = " & dayID), 0) = 0, "Õ–› «·ÌÊ„ " & msg, _
            passed, failed, Report
    msg = DeleteEmployeeDocument(docID)
    CheckHr Len(msg) = 0, "Õ–› «·ÊÀÌﬁ… " & msg, passed, failed, Report
    ws.Rollback
    inTrans = False
    GoTo Done
EH:
    CheckHr False, "Œÿ√: " & Err.Description, passed, failed, Report
    If inTrans Then ws.Rollback
Done:
    g_SilentMode = False
    Debug.Print "--- ‰ÃÕ: " & passed & " | ›‘·: " & failed
    If failed = 0 Then
        TestMsg "Ã„Ì⁄ «Œ »«—«  «·„Ê«—œ «·»‘—Ì… ‰«ÃÕ… (" & passed & " «Œ »«—«).", vbInformation + MSG_RTL, "TestHR"
        TestHR = True
    Else
        TestMsg "‰ÃÕ " & passed & " Ê›‘· " & failed & ":" & vbCrLf & vbCrLf & Report, vbExclamation + MSG_RTL, "TestHR"
    End If
End Function
