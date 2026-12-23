VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmClassrooms 
   Caption         =   "Tuition Management System - Classroom & schedule management"
   ClientHeight    =   8448.001
   ClientLeft      =   108
   ClientTop       =   456
   ClientWidth     =   13788
   OleObjectBlob   =   "frmClassrooms.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmClassrooms"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub btnExit_Click()
Unload Me
End Sub


Private Sub LoadClassroomList(ByVal searchText As String)
    Dim conn As Object, rs As Object
    Dim sql As String, safeSearch As String
    Dim rowIdx As Long
    
        On Error GoTo ErrHandler

    Me.lstClassrooms.Clear
    

    safeSearch = Replace(searchText, "'", "''")
    
   Set conn = CreateObject("ADODB.Connection")
    conn.Open GetConnString()
              
   sql = "SELECT C.ClassroomID, C.SubjectName, T.TeacherName, C.DayOfWeek, C.TimeSlot, C.MonthlyFee, C.Status " & _
         "FROM tblClassrooms AS C INNER JOIN tblTeachers AS T ON C.TeacherID = T.TeacherID "
          
          
    If safeSearch <> "" Then
        sql = sql & "WHERE C.SubjectName LIKE '%" & safeSearch & "%' OR C.ClassroomID LIKE '%" & safeSearch & "%' " & _
        "OR T.TeacherName LIKE '%" & safeSearch & "%' OR C.DayOfWeek LIKE '%" & safeSearch & "%' "
    End If
    
    
sql = sql & "ORDER BY C.ClassroomID DESC"


Set rs = conn.Execute(sql)
rowIdx = 0
Do While Not rs.EOF
Me.lstClassrooms.AddItem rs("ClassroomID")
Me.lstClassrooms.List(rowIdx, 1) = rs("SubjectName") & ""
Me.lstClassrooms.List(rowIdx, 2) = rs("TeacherName") & ""
Me.lstClassrooms.List(rowIdx, 3) = rs("DayOfWeek") & ""
Me.lstClassrooms.List(rowIdx, 4) = rs("TimeSlot") & ""
Me.lstClassrooms.List(rowIdx, 5) = "$" & Format(rs("MonthlyFee"), "0.00")
Me.lstClassrooms.List(rowIdx, 6) = rs("Status") & ""
rowIdx = rowIdx + 1
rs.MoveNext
Loop
rs.Close: conn.Close
Set rs = Nothing: Set conn = Nothing

Exit Sub


ErrHandler:
    MsgBox "LoadClassroomList Error (" & Err.Number & "): " & Err.Description & vbCrLf & vbCrLf & _
           "Check that all column names in tblClassrooms & tblTeachers match the blueprint.", vbCritical, "Error"
    If Not conn Is Nothing Then Set conn = Nothing
End Sub



' ====================================================================
' 1. INITIALIZE FORM: Load Active Teachers, Days, Preview C0001 & List
' ====================================================================
Private Sub UserForm_Initialize()
    ' Populate Days of the Week
    With Me.cmbDayOfWeek
        .Clear
        .AddItem "Monday"
        .AddItem "Tuesday"
        .AddItem "Wednesday"
        .AddItem "Thursday"
        .AddItem "Friday"
        .AddItem "Saturday"
        .AddItem "Sunday"
    End With
    
    ' Populate Status
    With Me.cmbStatus
        .Clear
        .AddItem "Active"
        .AddItem "Inactive"
        .Value = "Active"
    End With
    
    ' Configure ListBox Columns (ID, Subject, Teacher, Day, Time, Fee, Status)
    With Me.lstClassrooms
        .ColumnCount = 7
        .ColumnWidths = "65;120;115;95;105;55;50"
    End With
    
    LoadTeacherDropdown
    ResetForm
   LoadClassroomList ""
   
   
       ' ====================================================================
    ' TOOLTIPS (ControlTipText) & INPUT LIMITS FOR CLASSROOM'S MENU
    ' ====================================================================
    Me.txtSubjectName.MaxLength = 25 ' Matches Access Field Size (25)
    
    ' Input Fields
    Me.txtClassroomID.ControlTipText = "Auto-generated unique Classroom ID (Read-Only)"
    Me.txtSubjectName.ControlTipText = "Enter subject and level, max 25 characters (e.g., O-Level Maths)"
    Me.cmbTeacher.ControlTipText = "Select the active tutor assigned to teach this class"
    Me.cmbDayOfWeek.ControlTipText = "Select the day of the week this class takes place"
    Me.txtTimeSlot.ControlTipText = "Enter class schedule time (e.g., 02:00 PM - 04:00 PM)"
    Me.txtDurationHours.ControlTipText = "Enter session length in hours for tutor payroll (e.g., 1.5 or 2)"
    Me.txtMonthlyFee.ControlTipText = "Enter fixed monthly tuition fee in BND (e.g., 50.00)"
    Me.cmbStatus.ControlTipText = "Set status to Active (open for enrollment) or Inactive"
    
    ' Action Buttons
    Me.btnSave.ControlTipText = "Save and create a new classroom schedule in the database"
    Me.btnUpdate.ControlTipText = "Update details for the selected classroom schedule"
    Me.btnClear.ControlTipText = "Clear all input fields and reset for a new classroom entry"
    Me.btnExit.ControlTipText = "Close the Classroom & Schedule Management form"
    
    ' Search & ListBox
    Me.txtSearch.ControlTipText = "Type a Classroom ID, Subject, Teacher, or Day to filter the list below"
    Me.lstClassrooms.ControlTipText = "Click any classroom row to load its details into the form for editing"

End Sub

' Loads Active Teachers in format: "T0001 - Teacher Name"
Private Sub LoadTeacherDropdown()
    Dim conn As Object, rs As Object
    
    Me.cmbTeacher.Clear
    Set conn = CreateObject("ADODB.Connection")
    conn.Open GetConnString()
    
    Set rs = conn.Execute("SELECT TeacherID, TeacherName FROM tblTeachers WHERE Status = 'Active' ORDER BY TeacherName ASC")
    Do While Not rs.EOF
        Me.cmbTeacher.AddItem rs("TeacherID") & " - " & rs("TeacherName")
        rs.MoveNext
    Loop
    
    rs.Close: conn.Close
    Set rs = Nothing: Set conn = Nothing
End Sub

' ====================================================================
' 2. SAVE NEW CLASSROOM (Generates C0001 right before inserting)
' ====================================================================
Private Sub btnSave_Click()
    Dim conn As Object, cmd As Object
    Dim newID As String, selectedTeacherID As String
    Dim durVal As Double, feeVal As Currency
    
    ' Validation
    If Trim(Me.txtSubjectName.Value) = "" Or Me.cmbTeacher.ListIndex = -1 Or Me.cmbDayOfWeek.ListIndex = -1 Then
        MsgBox "Please enter Subject Name, select a Teacher, and choose a Day.", vbExclamation, "Missing Information"
        Exit Sub
    End If
    
    If Not IsNumeric(Me.txtDurationHours.Value) Or val(Me.txtDurationHours.Value) <= 0 Then
        MsgBox "Please enter valid Duration Hours (e.g., 1.5 or 2).", vbExclamation, "Invalid Duration"
        Me.txtDurationHours.SetFocus
        Exit Sub
    End If
    
    If Not IsNumeric(Me.txtMonthlyFee.Value) Or val(Me.txtMonthlyFee.Value) < 0 Then
        MsgBox "Please enter a valid numeric Monthly Fee (e.g., 50).", vbExclamation, "Invalid Fee"
        Me.txtMonthlyFee.SetFocus
        Exit Sub
    End If
    
    ' Extract "T0001" from "T0001 - Teacher Name"
    selectedTeacherID = Trim(Split(Me.cmbTeacher.Value, "-")(0))
    durVal = CDbl(Me.txtDurationHours.Value)
    feeVal = CCur(Me.txtMonthlyFee.Value)
    
    On Error GoTo ErrHandler
    newID = GenerateMasterID("tblClassrooms", "ClassroomID", "C")
    
    Set conn = CreateObject("ADODB.Connection")
    conn.Open GetConnString()
    
    Set cmd = CreateObject("ADODB.Command")
    cmd.ActiveConnection = conn
    cmd.CommandText = "INSERT INTO tblClassrooms (ClassroomID, SubjectName, TeacherID, DayOfWeek, TimeSlot, DurationHours, MonthlyFee, Status) " & _
                      "VALUES (?, ?, ?, ?, ?, ?, ?, ?)"
                      
    cmd.Parameters.Append cmd.CreateParameter("p1", 200, 1, 10, newID)
    cmd.Parameters.Append cmd.CreateParameter("p2", 200, 1, 100, Trim(Me.txtSubjectName.Value))
    cmd.Parameters.Append cmd.CreateParameter("p3", 200, 1, 10, selectedTeacherID)
    cmd.Parameters.Append cmd.CreateParameter("p4", 200, 1, 20, Me.cmbDayOfWeek.Value)
    cmd.Parameters.Append cmd.CreateParameter("p5", 200, 1, 30, Trim(Me.txtTimeSlot.Value))
    cmd.Parameters.Append cmd.CreateParameter("p6", 5, 1, , durVal)  ' Type 5 = Double
    cmd.Parameters.Append cmd.CreateParameter("p7", 6, 1, , feeVal)  ' Type 6 = Currency
    cmd.Parameters.Append cmd.CreateParameter("p8", 200, 1, 15, Me.cmbStatus.Value)
    
    cmd.Execute
    conn.Close
    Set cmd = Nothing: Set conn = Nothing
    
    MsgBox "Classroom created successfully with ID: " & newID, vbInformation, "Saved"
    ResetForm
    LoadClassroomList ""
    Exit Sub

ErrHandler:
    MsgBox "Error saving classroom: " & Err.Description, vbCritical, "Database Error"
    If Not conn Is Nothing Then Set conn = Nothing
End Sub

' ====================================================================
' 3. UPDATE EXISTING CLASSROOM
' ====================================================================
Private Sub btnUpdate_Click()
    Dim conn As Object, cmd As Object
    Dim selectedTeacherID As String
    Dim durVal As Double, feeVal As Currency
    
    If Trim(Me.txtSubjectName.Value) = "" Or Me.cmbTeacher.ListIndex = -1 Then
        MsgBox "Subject Name and Teacher are required.", vbExclamation, "Validation"
        Exit Sub
    End If
    
    If Not IsNumeric(Me.txtDurationHours.Value) Or Not IsNumeric(Me.txtMonthlyFee.Value) Then
        MsgBox "Duration Hours and Monthly Fee must be numeric.", vbExclamation, "Validation"
        Exit Sub
    End If
    
    selectedTeacherID = Trim(Split(Me.cmbTeacher.Value, "-")(0))
    durVal = CDbl(Me.txtDurationHours.Value)
    feeVal = CCur(Me.txtMonthlyFee.Value)
    
    On Error GoTo ErrHandler
    Set conn = CreateObject("ADODB.Connection")
    conn.Open GetConnString()
    
    Set cmd = CreateObject("ADODB.Command")
    cmd.ActiveConnection = conn
    cmd.CommandText = "UPDATE tblClassrooms SET SubjectName=?, TeacherID=?, DayOfWeek=?, TimeSlot=?, DurationHours=?, MonthlyFee=?, Status=? " & _
                      "WHERE ClassroomID=?"
                      
    cmd.Parameters.Append cmd.CreateParameter("p1", 200, 1, 100, Trim(Me.txtSubjectName.Value))
    cmd.Parameters.Append cmd.CreateParameter("p2", 200, 1, 10, selectedTeacherID)
    cmd.Parameters.Append cmd.CreateParameter("p3", 200, 1, 20, Me.cmbDayOfWeek.Value)
    cmd.Parameters.Append cmd.CreateParameter("p4", 200, 1, 30, Trim(Me.txtTimeSlot.Value))
    cmd.Parameters.Append cmd.CreateParameter("p5", 5, 1, , durVal)
    cmd.Parameters.Append cmd.CreateParameter("p6", 6, 1, , feeVal)
    cmd.Parameters.Append cmd.CreateParameter("p7", 200, 1, 15, Me.cmbStatus.Value)
    cmd.Parameters.Append cmd.CreateParameter("p8", 200, 1, 10, Me.txtClassroomID.Value)
    
    cmd.Execute
    conn.Close
    Set cmd = Nothing: Set conn = Nothing
    
    MsgBox "Classroom (" & Me.txtClassroomID.Value & ") updated!", vbInformation, "Updated"
    ResetForm
    LoadClassroomList Me.txtSearch.Value
    Exit Sub

ErrHandler:
    MsgBox "Error updating classroom: " & Err.Description, vbCritical, "Database Error"
    If Not conn Is Nothing Then Set conn = Nothing
End Sub

' ====================================================================
' 4. CLICKING A ROW LOADS CLASSROOM DATA FOR EDITING
' ====================================================================
Private Sub lstClassrooms_Click()
    Dim conn As Object, rs As Object
    Dim selectedID As String, tID As String
    Dim i As Long
    
    If Me.lstClassrooms.ListIndex = -1 Then Exit Sub
    selectedID = Me.lstClassrooms.List(Me.lstClassrooms.ListIndex, 0)
    
    Set conn = CreateObject("ADODB.Connection")
    conn.Open GetConnString()
    Set rs = conn.Execute("SELECT * FROM tblClassrooms WHERE ClassroomID = '" & selectedID & "'")
    
    If Not rs.EOF Then
        Me.txtClassroomID.Value = rs("ClassroomID")
        Me.txtSubjectName.Value = rs("SubjectName") & ""
        Me.cmbDayOfWeek.Value = rs("DayOfWeek") & ""
        Me.txtTimeSlot.Value = rs("TimeSlot") & ""
        Me.txtDurationHours.Value = rs("DurationHours")
        Me.txtMonthlyFee.Value = Format(rs("MonthlyFee"), "0.00")
        Me.cmbStatus.Value = rs("Status") & ""
        
        ' Match TeacherID in ComboBox
        tID = rs("TeacherID") & ""
        Me.cmbTeacher.ListIndex = -1
        For i = 0 To Me.cmbTeacher.ListCount - 1
            If Left(Me.cmbTeacher.List(i), Len(tID)) = tID Then
                Me.cmbTeacher.ListIndex = i
                Exit For
            End If
        Next i
        
        Me.btnSave.Enabled = False
        Me.btnUpdate.Enabled = True
    End If
    
    rs.Close: conn.Close
    Set rs = Nothing: Set conn = Nothing
End Sub

' ====================================================================
' 5. LIVE SEARCH & HELPER ROUTINES
' ====================================================================
Private Sub txtSearch_Change()
    LoadClassroomList Trim(Me.txtSearch.Value)
End Sub

Private Sub btnClear_Click()
    ResetForm
End Sub

Private Sub ResetForm()
    Me.txtClassroomID.Value = GenerateMasterID("tblClassrooms", "ClassroomID", "C")
    Me.txtSubjectName.Value = ""
    Me.cmbTeacher.ListIndex = -1
    Me.cmbDayOfWeek.ListIndex = -1
    Me.txtTimeSlot.Value = ""
    Me.txtDurationHours.Value = "2"
    Me.txtMonthlyFee.Value = "0.00"
    Me.cmbStatus.Value = "Active"
    
    Me.btnSave.Enabled = True
    Me.btnUpdate.Enabled = False
    Me.lstClassrooms.ListIndex = -1
End Sub
