VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmStudents 
   Caption         =   "Tuition Management System - Student Management"
   ClientHeight    =   8640.001
   ClientLeft      =   108
   ClientTop       =   456
   ClientWidth     =   13788
   OleObjectBlob   =   "frmStudents.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmStudents"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub btnExit_Click()
Unload Me
End Sub

' ====================================================================
' 1. INITIALIZE FORM: Populate Dropdowns, Preview Next ID & Load List
' ====================================================================
Private Sub UserForm_Initialize()
    ' Populate School Levels (Brunei standard levels)
    With Me.cmbSchoolLevel
        .Clear
        .AddItem "Primary (Year 1 - 5)"
        .AddItem "PSR (Year 6)"
        .AddItem "Lower Secondary (Year 7 - 8)"
        .AddItem "Upper Secondary (Year 9 - 11 / O-Level)"
        .AddItem "Sixth Form (A-Level)"
        .AddItem "Other"
    End With
    
    ' Populate Status
    With Me.cmbStatus
        .Clear
        .AddItem "Active"
        .AddItem "Inactive"
        .Value = "Active"
    End With
    
    ' Configure ListBox Columns (ID, Full Name, Level, Parent, Phone, Status)
    With Me.lstStudents
        .ColumnCount = 6
        .ColumnWidths = "55;120;130;115;90;55"
    End With
    
    ResetForm
    LoadStudentList ""
    
    
    
End Sub

' ====================================================================
' 2. SAVE NEW STUDENT (Generates S0001 right before inserting)
' ====================================================================
Private Sub btnSave_Click()
    Dim conn As Object, cmd As Object
    Dim newID As String
    
    ' Basic Validation
    If Trim(Me.txtFullName.Value) = "" Or Trim(Me.txtParentPhone.Value) = "" Then
        MsgBox "Please enter at least the Student Full Name and Parent Phone.", vbExclamation, "Missing Information"
        Exit Sub
    End If
    
    On Error GoTo ErrHandler
    ' Generate fresh ID at the exact moment of saving
    newID = GenerateMasterID("tblStudents", "StudentID", "S")
    
    Set conn = CreateObject("ADODB.Connection")
    conn.Open GetConnString()
    
    Set cmd = CreateObject("ADODB.Command")
    cmd.ActiveConnection = conn
    cmd.CommandText = "INSERT INTO tblStudents (StudentID, FullName, IC_Number, SchoolLevel, ParentName, ParentPhone, JoinDate, Status) " & _
                      "VALUES (?, ?, ?, ?, ?, ?, ?, ?)"
                      
    cmd.Parameters.Append cmd.CreateParameter("p1", 200, 1, 10, newID)
    cmd.Parameters.Append cmd.CreateParameter("p2", 200, 1, 100, Trim(Me.txtFullName.Value))
    cmd.Parameters.Append cmd.CreateParameter("p3", 200, 1, 20, Trim(Me.txtIC.Value))
    cmd.Parameters.Append cmd.CreateParameter("p4", 200, 1, 30, Me.cmbSchoolLevel.Value)
    cmd.Parameters.Append cmd.CreateParameter("p5", 200, 1, 100, Trim(Me.txtParentName.Value))
    cmd.Parameters.Append cmd.CreateParameter("p6", 200, 1, 25, Trim(Me.txtParentPhone.Value))
    cmd.Parameters.Append cmd.CreateParameter("p7", 7, 1, , Date) ' Today's date
    cmd.Parameters.Append cmd.CreateParameter("p8", 200, 1, 15, Me.cmbStatus.Value)
    
    cmd.Execute
    conn.Close
    Set cmd = Nothing: Set conn = Nothing
    
    MsgBox "Student registered successfully with ID: " & newID, vbInformation, "Saved"
    ResetForm
    LoadStudentList ""
    Exit Sub

ErrHandler:
    MsgBox "Error saving student: " & Err.Description, vbCritical, "Database Error"
    If Not conn Is Nothing Then Set conn = Nothing
End Sub

' ====================================================================
' 3. UPDATE EXISTING STUDENT
' ====================================================================
Private Sub btnUpdate_Click()
    Dim conn As Object, cmd As Object
    Dim confirmUpdate As VbMsgBoxResult
    
    ' Ask for confirmation before updating the student record
    confirmUpdate = MsgBox("Are you sure you want to update this student record (" & Me.lblStudentID.Caption & " - " & Trim(Me.txtFullName.Value) & ")?", _
                           vbYesNo + vbQuestion, "Confirm Update")
                           
    If confirmUpdate = vbNo Then Exit Sub

    
    If Trim(Me.txtFullName.Value) = "" Then
        MsgBox "Student Full Name cannot be empty.", vbExclamation, "Validation"
        Exit Sub
    End If
    
    On Error GoTo ErrHandler
    Set conn = CreateObject("ADODB.Connection")
    conn.Open GetConnString()
    
    Set cmd = CreateObject("ADODB.Command")
    cmd.ActiveConnection = conn
    cmd.CommandText = "UPDATE tblStudents SET FullName=?, IC_Number=?, SchoolLevel=?, ParentName=?, ParentPhone=?, Status=? " & _
                      "WHERE StudentID=?"
                      
    cmd.Parameters.Append cmd.CreateParameter("p1", 200, 1, 100, Trim(Me.txtFullName.Value))
    cmd.Parameters.Append cmd.CreateParameter("p2", 200, 1, 20, Trim(Me.txtIC.Value))
    cmd.Parameters.Append cmd.CreateParameter("p3", 200, 1, 30, Me.cmbSchoolLevel.Value)
    cmd.Parameters.Append cmd.CreateParameter("p4", 200, 1, 100, Trim(Me.txtParentName.Value))
    cmd.Parameters.Append cmd.CreateParameter("p5", 200, 1, 25, Trim(Me.txtParentPhone.Value))
    cmd.Parameters.Append cmd.CreateParameter("p6", 200, 1, 15, Me.cmbStatus.Value)
    cmd.Parameters.Append cmd.CreateParameter("p7", 200, 1, 10, Me.txtStudentID.Value)
    
    cmd.Execute
    conn.Close
    Set cmd = Nothing: Set conn = Nothing
    
    MsgBox "Student record (" & Me.txtStudentID.Value & ") updated!", vbInformation, "Updated"
    ResetForm
    LoadStudentList Me.txtSearch.Value
    Exit Sub

ErrHandler:
    MsgBox "Error updating student: " & Err.Description, vbCritical, "Database Error"
    If Not conn Is Nothing Then Set conn = Nothing
End Sub

' ====================================================================
' 4. CLICKING A ROW IN THE LISTBOX LOADS DATA INTO THE FORM FOR EDITING
' ====================================================================
Private Sub lstStudents_Click()
    Dim conn As Object, rs As Object
    Dim selectedID As String
    
    If Me.lstStudents.ListIndex = -1 Then Exit Sub
    selectedID = Me.lstStudents.List(Me.lstStudents.ListIndex, 0)
    
    Set conn = CreateObject("ADODB.Connection")
    conn.Open GetConnString()
    Set rs = conn.Execute("SELECT * FROM tblStudents WHERE StudentID = '" & selectedID & "'")
    
    If Not rs.EOF Then
        Me.txtStudentID.Value = rs("StudentID")
        Me.txtFullName.Value = rs("FullName") & ""
        Me.txtIC.Value = rs("IC_Number") & ""
        Me.cmbSchoolLevel.Value = rs("SchoolLevel") & ""
        Me.txtParentName.Value = rs("ParentName") & ""
        Me.txtParentPhone.Value = rs("ParentPhone") & ""
        Me.cmbStatus.Value = rs("Status") & ""
        
        ' Switch button states to Edit mode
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
    LoadStudentList Trim(Me.txtSearch.Value)
End Sub

Private Sub btnClear_Click()
    ResetForm
End Sub

Private Sub ResetForm()
    Me.txtStudentID.Value = GenerateMasterID("tblStudents", "StudentID", "S")
    Me.txtFullName.Value = ""
    Me.txtIC.Value = ""
    Me.cmbSchoolLevel.ListIndex = -1
    Me.txtParentName.Value = ""
    Me.txtParentPhone.Value = ""
    Me.cmbStatus.Value = "Active"
    
    Me.btnSave.Enabled = True
    Me.btnUpdate.Enabled = False
    Me.lstStudents.ListIndex = -1
End Sub

Private Sub LoadStudentList(ByVal searchText As String)
    Dim conn As Object, rs As Object
    Dim sql As String, safeSearch As String
    Dim rowIdx As Long
    
    Me.lstStudents.Clear
    safeSearch = Replace(searchText, "'", "''") ' Prevent apostrophe syntax errors
    
    Set conn = CreateObject("ADODB.Connection")
    conn.Open GetConnString()
    
    sql = "SELECT StudentID, FullName, SchoolLevel, ParentName, ParentPhone, Status FROM tblStudents "
    If safeSearch <> "" Then
        sql = sql & "WHERE FullName LIKE '%" & safeSearch & "%' OR StudentID LIKE '%" & safeSearch & "%' OR ParentPhone LIKE '%" & safeSearch & "%' "
    End If
    sql = sql & "ORDER BY StudentID DESC"
    
    Set rs = conn.Execute(sql)
    rowIdx = 0
    Do While Not rs.EOF
        Me.lstStudents.AddItem rs("StudentID")
        Me.lstStudents.List(rowIdx, 1) = rs("FullName") & ""
        Me.lstStudents.List(rowIdx, 2) = rs("SchoolLevel") & ""
        Me.lstStudents.List(rowIdx, 3) = rs("ParentName") & ""
        Me.lstStudents.List(rowIdx, 4) = rs("ParentPhone") & ""
        Me.lstStudents.List(rowIdx, 5) = rs("Status") & ""
        rowIdx = rowIdx + 1
        rs.MoveNext
    Loop
    
    rs.Close: conn.Close
    Set rs = Nothing: Set conn = Nothing
End Sub

