VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmAttendances 
   Caption         =   "Tuition Management System - Daily Attendance Tracker"
   ClientHeight    =   7308
   ClientLeft      =   108
   ClientTop       =   456
   ClientWidth     =   13788
   OleObjectBlob   =   "frmAttendances.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmAttendances"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub btnExit_Click()
Unload Me
End Sub

' ====================================================================
' 1. INITIALIZE FORM: Load Active Classes, Statuses & Today's Date
' ====================================================================
Private Sub UserForm_Initialize()
    With Me.cmbStatus
        .Clear
        .AddItem "Present"
        .AddItem "Absent"
        .AddItem "Late"
        .AddItem "Excused"
        .Value = "Present"
    End With
    
    ' Configure ListBox Columns (StudentID, FullName, Status, Remarks)
    With Me.lstRoster
        .ColumnCount = 4
        .ColumnWidths = "109;165;125;45"
    End With
    
    Me.txtClassDate.Value = Format(Date, "dd-mmm-yyyy")
    LoadClassroomDropdown
    
        ' ====================================================================
    ' TOOLTIPS (ControlTipText) FOR ALL CONTROLS ON ATTENDANCE'S MENU
    ' ====================================================================
    ' Session & Status Inputs
    Me.cmbClassroom.ControlTipText = "Select an active classroom to automatically load its enrolled students"
    Me.txtClassDate.ControlTipText = "Enter the date of the class session (e.g., 20-Dec-2026)"
    Me.cmbStatus.ControlTipText = "Select Present, Absent, Late, or Excused for the highlighted student"
    Me.txtRemarks.ControlTipText = "Enter an optional note for this student (e.g., MC, Traffic, Parent informed)"
    
    ' Roster & Action Buttons
    Me.lstRoster.ControlTipText = "Click any student in the roster to change their attendance status or add remarks"
    Me.btnApplyStatus.ControlTipText = "Apply the selected Status and Remarks to the highlighted student in the list"
    Me.btnSaveAll.ControlTipText = "Save attendance records for the entire class roster into the database"
    Me.btnClear.ControlTipText = "Clear the current class selection and reset the form"
    Me.btnExit.ControlTipText = "Close the Daily Attendance Tracker form"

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
' 2. SELECTING A CLASS AUTOMATICALLY LOADS ITS ENROLLED STUDENTS
' ====================================================================
Private Sub cmbClassroom_Change()
    Dim conn As Object, rs As Object
    Dim cID As String
    Dim rowIdx As Long
    
    With Me.lstRoster
        .Clear
        .ColumnCount = 4
    End With
    
    If Me.cmbClassroom.ListIndex = -1 Then Exit Sub
    cID = Trim(Split(Me.cmbClassroom.Value, "-")(0))
    
    Set conn = CreateObject("ADODB.Connection")
    conn.Open GetConnString()
    
    ' Fetch all active students enrolled in this specific class
    Set rs = conn.Execute("SELECT S.StudentID, S.FullName " & _
                          "FROM (tblEnrollments AS E INNER JOIN tblStudents AS S ON E.StudentID = S.StudentID) " & _
                          "WHERE E.ClassroomID = '" & cID & "' AND E.[Status] = 'Active' AND S.[Status] = 'Active' " & _
                          "ORDER BY S.FullName ASC")
    rowIdx = 0
    Do While Not rs.EOF
        Me.lstRoster.AddItem rs.Fields(0).Value & ""
        Me.lstRoster.List(rowIdx, 1) = rs.Fields(1).Value & ""
        Me.lstRoster.List(rowIdx, 2) = "Present" ' Default everyone to Present to save time
        Me.lstRoster.List(rowIdx, 3) = ""
        rowIdx = rowIdx + 1
        rs.MoveNext
    Loop
    
    rs.Close: conn.Close
    Set rs = Nothing: Set conn = Nothing
    
    If rowIdx = 0 Then
        MsgBox "No active students are enrolled in this class yet.", vbInformation, "Empty Roster"
    End If
End Sub

' Clicking a student in the roster loads their current status & remarks into the boxes
Private Sub lstRoster_Click()
    Dim idx As Long
    idx = Me.lstRoster.ListIndex
    If idx = -1 Then Exit Sub
    
    Me.cmbStatus.Value = Me.lstRoster.List(idx, 2)
    Me.txtRemarks.Value = Me.lstRoster.List(idx, 3)
End Sub

' ====================================================================
' 3. UPDATE SELECTED STUDENT'S STATUS IN THE LIST
' ====================================================================
Private Sub btnApplyStatus_Click()
    Dim idx As Long
    idx = Me.lstRoster.ListIndex
    
    If idx = -1 Then
        MsgBox "Please click on a student in the list first.", vbExclamation, "No Student Selected"
        Exit Sub
    End If
    
    Me.lstRoster.List(idx, 2) = Me.cmbStatus.Value
    Me.lstRoster.List(idx, 3) = Trim(Me.txtRemarks.Value)
    Me.txtRemarks.Value = ""
End Sub

' ====================================================================
' 4. SAVE ENTIRE CLASS ATTENDANCE (Generates 20261214A001, A002...)
' ====================================================================
Private Sub btnSaveAll_Click()
    Dim conn As Object, cmd As Object, rsCheck As Object
    Dim cID As String, newAttID As String
    Dim classDt As Date
    Dim i As Long
    
    If Me.cmbClassroom.ListIndex = -1 Then
        MsgBox "Please select a Classroom.", vbExclamation, "Missing Information"
        Exit Sub
    End If
    
    If Me.lstRoster.ListCount = 0 Then
        MsgBox "There are no students in this class roster to save.", vbExclamation, "Empty Roster"
        Exit Sub
    End If
    
    If Not IsDate(Me.txtClassDate.Value) Then
        MsgBox "Please enter a valid Class Date (e.g., 14-Dec-2026).", vbExclamation, "Invalid Date"
        Me.txtClassDate.SetFocus
        Exit Sub
    End If
    
    cID = Trim(Split(Me.cmbClassroom.Value, "-")(0))
    classDt = CDate(Me.txtClassDate.Value)
    
    On Error GoTo ErrHandler
    Set conn = CreateObject("ADODB.Connection")
    conn.Open GetConnString()
    
    
    ' Check if attendance for this class & date already exists
    Set rsCheck = conn.Execute("SELECT AttendanceID FROM tblAttendance WHERE ClassroomID='" & cID & "' AND ClassDate=#" & Format(classDt, "yyyy-mm-dd") & "#")
    If Not rsCheck.EOF Then
        rsCheck.Close
        If MsgBox("Attendance for this class on " & Format(classDt, "dd-mmm-yyyy") & " already exists." & vbCrLf & vbCrLf & _
                  "Do you want to overwrite it with the updated statuses?", vbYesNo + vbQuestion, "Update Existing Attendance") = vbNo Then
            conn.Close
            Exit Sub
        End If
        ' Delete the old entries for this class & date so the loop saves fresh updated records
        conn.Execute "DELETE FROM tblAttendance WHERE ClassroomID='" & cID & "' AND ClassDate=#" & Format(classDt, "yyyy-mm-dd") & "#"
    Else
        rsCheck.Close
    End If

    
    
    
    ' Loop through every student in the roster and insert into tblAttendance
    For i = 0 To Me.lstRoster.ListCount - 1
        newAttID = GenerateDailyTxID("tblAttendance", "AttendanceID", "A")
        
        Set cmd = CreateObject("ADODB.Command")
        cmd.ActiveConnection = conn
        cmd.CommandText = "INSERT INTO tblAttendance (AttendanceID, ClassroomID, StudentID, ClassDate, [Status], Remarks) " & _
                          "VALUES (?, ?, ?, ?, ?, ?)"
                          
        cmd.Parameters.Append cmd.CreateParameter("p1", 200, 1, 25, newAttID)
        cmd.Parameters.Append cmd.CreateParameter("p2", 200, 1, 10, cID)
        cmd.Parameters.Append cmd.CreateParameter("p3", 200, 1, 10, Me.lstRoster.List(i, 0))
        cmd.Parameters.Append cmd.CreateParameter("p4", 7, 1, , classDt)
        cmd.Parameters.Append cmd.CreateParameter("p5", 200, 1, 15, Me.lstRoster.List(i, 2))
        cmd.Parameters.Append cmd.CreateParameter("p6", 200, 1, 100, Me.lstRoster.List(i, 3))
        
        cmd.Execute
        Set cmd = Nothing
    Next i
    
    conn.Close
    Set conn = Nothing
    
    MsgBox "Attendance saved for " & Me.lstRoster.ListCount & " student(s)!", vbInformation, "Attendance Recorded"
    ResetForm
    Exit Sub

ErrHandler:
    MsgBox "Error saving attendance: " & Err.Description, vbCritical, "Database Error"
    If Not conn Is Nothing Then Set conn = Nothing
End Sub

' ====================================================================
' 5. RESET HELPER
' ====================================================================
Private Sub btnClear_Click()
    ResetForm
End Sub

Private Sub ResetForm()
    Me.cmbClassroom.ListIndex = -1
    Me.lstRoster.Clear
    Me.txtClassDate.Value = Format(Date, "dd-mmm-yyyy")
    Me.cmbStatus.Value = "Present"
    Me.txtRemarks.Value = ""
End Sub


