VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmEnrollments 
   Caption         =   "Tuition Management System - Student Class Enrollments"
   ClientHeight    =   8640.001
   ClientLeft      =   108
   ClientTop       =   456
   ClientWidth     =   13788
   OleObjectBlob   =   "frmEnrollments.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmEnrollments"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub btnExit_Click()
Unload Me
End Sub

' ====================================================================
' 1. INITIALIZE FORM: Load Active Students, Active Classes & Preview ID
' ====================================================================
Private Sub UserForm_Initialize()
    With Me.cmbStatus
        .Clear
        .AddItem "Active"
        .AddItem "Dropped"
        .Value = "Active"
    End With
    
    ' Configure ListBox Columns (EnrollID, Student, Subject, Schedule, RegFee, Status)
    With Me.lstEnrollments
        .ColumnCount = 6
        .ColumnWidths = "85;120;95;135;55;50"
    End With
    
     LoadStudentDropdown
     LoadClassroomDropdown
     ResetForm
     LoadEnrollmentList ""
     
         ' ====================================================================
    ' TOOLTIPS (ControlTipText) FOR ALL CONTROLS ON ENROLLMENT'S MENU
    ' ====================================================================
    ' Input & Display Fields
    Me.lblEnrollID.ControlTipText = "Auto-generated daily Enrollment ID (Read-Only)"
    Me.cmbStudent.ControlTipText = "Select an active student to enroll into a class"
    Me.cmbClassroom.ControlTipText = "Select an active classroom and schedule"
    Me.txtRegFee.ControlTipText = "Enter one-time registration or material fee in BND (enter 0.00 if waived)"
    Me.cmbStatus.ControlTipText = "Set enrollment status to Active or Dropped"
    
    ' Action Buttons
    Me.btnEnroll.ControlTipText = "Enroll the selected student into the chosen class"
    Me.btnUpdate.ControlTipText = "Save changes to the selected enrollment's registration fee or status"
    Me.btnClear.ControlTipText = "Clear all selections and reset for a new enrollment"
    Me.btnExit.ControlTipText = "Close the Student Class Enrollment form"
    
    ' Search & ListBox
    Me.txtSearch.ControlTipText = "Type an Enrollment ID, Student Name, or Subject to filter the list below"
    Me.lstEnrollments.ControlTipText = "Click any enrollment row to load its details for editing"

End Sub

Private Sub LoadStudentDropdown()
    Dim conn As Object, rs As Object
    Me.cmbStudent.Clear
    Set conn = CreateObject("ADODB.Connection")
    conn.Open GetConnString()
    
    Set rs = conn.Execute("SELECT StudentID, FullName FROM tblStudents WHERE [Status] = 'Active' ORDER BY FullName ASC")
    Do While Not rs.EOF
        Me.cmbStudent.AddItem rs.Fields(0).Value & " - " & rs.Fields(1).Value
        rs.MoveNext
    Loop
    rs.Close: conn.Close
    Set rs = Nothing: Set conn = Nothing
End Sub

Private Sub LoadClassroomDropdown()
    Dim conn As Object, rs As Object
    Me.cmbClassroom.Clear
    Set conn = CreateObject("ADODB.Connection")
    conn.Open GetConnString()
    
    Set rs = conn.Execute("SELECT ClassroomID, SubjectName, DayOfWeek, TimeSlot FROM tblClassrooms WHERE [Status] = 'Active' ORDER BY SubjectName ASC")
    Do While Not rs.EOF
        Me.cmbClassroom.AddItem rs.Fields(0).Value & " - " & rs.Fields(1).Value & " (" & rs.Fields(2).Value & " " & rs.Fields(3).Value & ")"
        rs.MoveNext
    Loop
    rs.Close: conn.Close
    Set rs = Nothing: Set conn = Nothing
End Sub

' ====================================================================
' 2. ENROLL STUDENT (Generates YYYYMMDDE001 & prevents duplicates)
' ====================================================================
Private Sub btnEnroll_Click()
    Dim conn As Object, cmd As Object, rsCheck As Object
    Dim newID As String, sID As String, cID As String
    Dim regFee As Currency
    
    If Me.cmbStudent.ListIndex = -1 Or Me.cmbClassroom.ListIndex = -1 Then
        MsgBox "Please select both a Student and a Classroom.", vbExclamation, "Missing Information"
        Exit Sub
    End If
    
    If Not IsNumeric(Me.txtRegFee.Value) Or val(Me.txtRegFee.Value) < 0 Then
        MsgBox "Please enter a valid Registration Fee (enter 0 if none).", vbExclamation, "Invalid Fee"
        Me.txtRegFee.SetFocus
        Exit Sub
    End If
    
    sID = Trim(Split(Me.cmbStudent.Value, "-")(0))
    cID = Trim(Split(Me.cmbClassroom.Value, "-")(0))
    regFee = CCur(Me.txtRegFee.Value)
    
    On Error GoTo ErrHandler
    Set conn = CreateObject("ADODB.Connection")
    conn.Open GetConnString()
    
    ' Prevent duplicate active enrollment in the same class
    Set rsCheck = conn.Execute("SELECT EnrollID FROM tblEnrollments WHERE StudentID='" & sID & "' AND ClassroomID='" & cID & "' AND [Status]='Active'")
    If Not rsCheck.EOF Then
        MsgBox "This student is already actively enrolled in that class (" & rsCheck.Fields(0).Value & ").", vbExclamation, "Duplicate Enrollment"
        rsCheck.Close: conn.Close
        Exit Sub
    End If
    rsCheck.Close
    
    ' Generate Daily Transaction ID: YYYYMMDDE001
    newID = GenerateDailyTxID("tblEnrollments", "EnrollID", "E")
    
    Set cmd = CreateObject("ADODB.Command")
    cmd.ActiveConnection = conn
    cmd.CommandText = "INSERT INTO tblEnrollments (EnrollID, StudentID, ClassroomID, EnrollDate, RegFeePaid, [Status]) " & _
                      "VALUES (?, ?, ?, ?, ?, ?)"
                      
    cmd.Parameters.Append cmd.CreateParameter("p1", 200, 1, 15, newID)
    cmd.Parameters.Append cmd.CreateParameter("p2", 200, 1, 10, sID)
    cmd.Parameters.Append cmd.CreateParameter("p3", 200, 1, 10, cID)
    cmd.Parameters.Append cmd.CreateParameter("p4", 7, 1, , Date)
    cmd.Parameters.Append cmd.CreateParameter("p5", 6, 1, , regFee)
    cmd.Parameters.Append cmd.CreateParameter("p6", 200, 1, 15, Me.cmbStatus.Value)
    
    cmd.Execute
    conn.Close
    Set cmd = Nothing: Set conn = Nothing
    
    MsgBox "Student enrolled successfully! Enrollment ID: " & newID, vbInformation, "Enrolled"
    ResetForm
    LoadEnrollmentList ""
    Exit Sub

ErrHandler:
    MsgBox "Error saving enrollment: " & Err.Description, vbCritical, "Database Error"
    If Not conn Is Nothing Then Set conn = Nothing
End Sub

' ====================================================================
' 3. UPDATE ENROLLMENT STATUS (e.g., Active -> Dropped)
' ====================================================================
Private Sub btnUpdate_Click()
    Dim conn As Object, cmd As Object
    Dim regFee As Currency
    
    If Not IsNumeric(Me.txtRegFee.Value) Then regFee = 0 Else regFee = CCur(Me.txtRegFee.Value)
    
    On Error GoTo ErrHandler
    Set conn = CreateObject("ADODB.Connection")
    conn.Open GetConnString()
    
    Set cmd = CreateObject("ADODB.Command")
    cmd.ActiveConnection = conn
    cmd.CommandText = "UPDATE tblEnrollments SET RegFeePaid=?, [Status]=? WHERE EnrollID=?"
    
    cmd.Parameters.Append cmd.CreateParameter("p1", 6, 1, , regFee)
    cmd.Parameters.Append cmd.CreateParameter("p2", 200, 1, 15, Me.cmbStatus.Value)
    cmd.Parameters.Append cmd.CreateParameter("p3", 200, 1, 25, Me.lblEnrollID.Caption)
    
    cmd.Execute
    conn.Close
    Set cmd = Nothing: Set conn = Nothing
    
    MsgBox "Enrollment (" & Me.lblEnrollID.Caption & ") updated!", vbInformation, "Updated"
    ResetForm
    LoadEnrollmentList Me.txtSearch.Value
    Exit Sub

ErrHandler:
    MsgBox "Error updating enrollment: " & Err.Description, vbCritical, "Database Error"
    If Not conn Is Nothing Then Set conn = Nothing
End Sub

' ====================================================================
' 4. CLICKING A ROW LOADS ENROLLMENT FOR STATUS UPDATE
' ====================================================================
Private Sub lstEnrollments_Click()
    Dim conn As Object, rs As Object
    Dim selectedID As String, sID As String, cID As String
    Dim i As Long
    
    
   

    
    If Me.lstEnrollments.ListIndex = -1 Then Exit Sub
    selectedID = Me.lstEnrollments.List(Me.lstEnrollments.ListIndex, 0)
    
    Set conn = CreateObject("ADODB.Connection")
    conn.Open GetConnString()
    Set rs = conn.Execute("SELECT * FROM tblEnrollments WHERE EnrollID = '" & selectedID & "'")
    
    If Not rs.EOF Then
        
        Me.lblEnrollID.Caption = rs("EnrollID")
        Me.txtRegFee.Value = Format(rs("RegFeePaid"), "0.00")
        Me.cmbStatus.Value = rs("Status") & ""
        
        sID = rs("StudentID") & ""
        For i = 0 To Me.cmbStudent.ListCount - 1
            If Left(Me.cmbStudent.List(i), Len(sID)) = sID Then Me.cmbStudent.ListIndex = i: Exit For
        Next i
        
        cID = rs("ClassroomID") & ""
        For i = 0 To Me.cmbClassroom.ListCount - 1
            If Left(Me.cmbClassroom.List(i), Len(cID)) = cID Then Me.cmbClassroom.ListIndex = i: Exit For
        Next i
        
        Me.cmbStudent.Enabled = False
        Me.cmbClassroom.Enabled = False
        Me.btnEnroll.Enabled = False
        Me.btnUpdate.Enabled = True
    End If
    
    rs.Close: conn.Close
    Set rs = Nothing: Set conn = Nothing
End Sub

' ====================================================================
' 5. SEARCH & HELPER ROUTINES
' ====================================================================
Private Sub txtSearch_Change()
    LoadEnrollmentList Trim(Me.txtSearch.Value)
End Sub

Private Sub btnClear_Click()
    ResetForm
End Sub

Private Sub ResetForm()
    
    Me.lblEnrollID.Caption = GenerateDailyTxID("tblEnrollments", "EnrollID", "E")
    
    
    Me.cmbStudent.ListIndex = -1
    Me.cmbClassroom.ListIndex = -1
    Me.txtRegFee.Value = "0.00"
    Me.cmbStatus.Value = "Active"
    
    Me.cmbStudent.Enabled = True
    Me.cmbClassroom.Enabled = True
    Me.btnEnroll.Enabled = True
    Me.btnUpdate.Enabled = False
    Me.lstEnrollments.ListIndex = -1
End Sub

Private Sub LoadEnrollmentList(ByVal searchText As String)
    Dim conn As Object, rs As Object
    Dim sql As String, safeSearch As String
    Dim rowIdx As Long
    
    On Error GoTo ErrHandler
    With Me.lstEnrollments
        .Clear
        .ColumnCount = 6
    End With
    
    safeSearch = Replace(searchText, "'", "''")
    
    Set conn = CreateObject("ADODB.Connection")
    conn.Open GetConnString()
    
    ' Triple JOIN to show Student Name + Subject Name + Day/Time
    sql = "SELECT E.EnrollID, S.FullName, C.SubjectName, C.DayOfWeek & ' ' & C.TimeSlot AS Sched, E.RegFeePaid, E.[Status] AS EnrollStatus " & _
          "FROM ((tblEnrollments AS E INNER JOIN tblStudents AS S ON E.StudentID = S.StudentID) " & _
          "INNER JOIN tblClassrooms AS C ON E.ClassroomID = C.ClassroomID) "
          
    If safeSearch <> "" Then
        sql = sql & "WHERE S.FullName LIKE '%" & safeSearch & "%' OR C.SubjectName LIKE '%" & safeSearch & "%' OR E.EnrollID LIKE '%" & safeSearch & "%' "
    End If
    sql = sql & "ORDER BY E.EnrollID DESC"
    
    Set rs = conn.Execute(sql)
    rowIdx = 0
    Do While Not rs.EOF
        Me.lstEnrollments.AddItem rs.Fields(0).Value & ""
        Me.lstEnrollments.List(rowIdx, 1) = rs.Fields(1).Value & ""
        Me.lstEnrollments.List(rowIdx, 2) = rs.Fields(2).Value & ""
        Me.lstEnrollments.List(rowIdx, 3) = rs.Fields(3).Value & ""
        Me.lstEnrollments.List(rowIdx, 4) = "$" & Format(rs.Fields(4).Value, "0.00")
        Me.lstEnrollments.List(rowIdx, 5) = rs.Fields(5).Value & ""
        rowIdx = rowIdx + 1
        rs.MoveNext
    Loop
    
    rs.Close: conn.Close
    Set rs = Nothing: Set conn = Nothing
    Exit Sub

ErrHandler:
    MsgBox "LoadEnrollmentList Error (" & Err.Number & "): " & Err.Description, vbCritical, "Error"
End Sub

