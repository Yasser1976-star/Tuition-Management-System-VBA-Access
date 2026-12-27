VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmTeachers 
   Caption         =   "Tuition Management System - Teacher's Management"
   ClientHeight    =   8640.001
   ClientLeft      =   108
   ClientTop       =   456
   ClientWidth     =   13788
   OleObjectBlob   =   "frmTeachers.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmTeachers"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdExit_Click()
Unload Me
End Sub

Private Sub btnExit_Click()
Unload Me
End Sub

' ====================================================================
' 1. INITIALIZE FORM: Populate Dropdowns, Preview T0001 & Load List
' ====================================================================
Private Sub UserForm_Initialize()
    With Me.cmbPayType
        .Clear
        .AddItem "Hourly"
        .AddItem "Fixed"
        .Value = "Hourly"
    End With
    
    With Me.cmbStatus
        .Clear
        .AddItem "Active"
        .AddItem "Inactive"
        .Value = "Active"
    End With
    
    ' Configure ListBox Columns (ID, Name, Phone, Specialization, Pay Type/Rate, Status)
    With Me.lstTeachers
        .ColumnCount = 6
        .ColumnWidths = "55;130;85;110;95;55"
    End With
    
    ResetForm
    LoadTeacherList ""
    
     ' ====================================================================
    ' TOOLTIPS (ControlTipText) FOR ALL CONTROLS ON TEACHER'S MENU
    ' ====================================================================
    ' Input Fields
    Me.lblTeacherID.ControlTipText = "Auto-generated unique Teacher ID (Read-Only)"
    Me.txtTeacherName.ControlTipText = "Enter the teacher's full name"
    Me.txtPhone.ControlTipText = "Enter teacher's contact or WhatsApp number (e.g., 8170007)"
    Me.txtSpecialization.ControlTipText = "Enter subject(s) taught (e.g., Mathematics, Science, English)"
    Me.cmbPayType.ControlTipText = "Select whether the tutor is paid Hourly or a Fixed monthly rate"
    Me.txtPayRate.ControlTipText = "Enter the pay rate amount in BND (e.g., 25.00)"
    Me.cmbStatus.ControlTipText = "Set status to Active (available for classes) or Inactive"
    
    ' Action Buttons
    Me.btnSave.ControlTipText = "Save and register a new teacher record to the database"
    Me.btnUpdate.ControlTipText = "Update details for the selected teacher record"
    Me.btnClear.ControlTipText = "Clear all input fields and reset for a new teacher entry"
    Me.btnExit.ControlTipText = "Close the Teacher's Management form"
    
    ' Search & ListBox
    Me.txtSearch.ControlTipText = "Type a Teacher ID, Name, or Subject to filter the list below"
    Me.lstTeachers.ControlTipText = "Click any teacher row to load their details into the form for editing"
End Sub

' ====================================================================
' 2. SAVE NEW TEACHER (Generates T0001 right before inserting)
' ====================================================================
Private Sub btnSave_Click()
    Dim conn As Object, cmd As Object
    Dim newID As String
    Dim payVal As Currency
    
    ' Validation
    If Trim(Me.txtTeacherName.Value) = "" Or Trim(Me.txtPhone.Value) = "" Then
        MsgBox "Please enter at least the Teacher Name and Phone Number.", vbExclamation, "Missing Information"
        Exit Sub
    End If
    
    If Not IsNumeric(Me.txtPayRate.Value) Or val(Me.txtPayRate.Value) < 0 Then
        MsgBox "Please enter a valid numeric Pay Rate (e.g., 25).", vbExclamation, "Invalid Pay Rate"
        Me.txtPayRate.SetFocus
        Exit Sub
    End If
    
    payVal = CCur(Me.txtPayRate.Value)
    
    On Error GoTo ErrHandler
    newID = GenerateMasterID("tblTeachers", "TeacherID", "T")
    
    Set conn = CreateObject("ADODB.Connection")
    conn.Open GetConnString()
    
    Set cmd = CreateObject("ADODB.Command")
    cmd.ActiveConnection = conn
    cmd.CommandText = "INSERT INTO tblTeachers (TeacherID, TeacherName, Phone, Specialization, PayType, PayRate, Status) " & _
                      "VALUES (?, ?, ?, ?, ?, ?, ?)"
                      
    cmd.Parameters.Append cmd.CreateParameter("p1", 200, 1, 10, newID)
    cmd.Parameters.Append cmd.CreateParameter("p2", 200, 1, 100, Trim(Me.txtTeacherName.Value))
    cmd.Parameters.Append cmd.CreateParameter("p3", 200, 1, 25, Trim(Me.txtPhone.Value))
    cmd.Parameters.Append cmd.CreateParameter("p4", 200, 1, 100, Trim(Me.txtSpecialization.Value))
    cmd.Parameters.Append cmd.CreateParameter("p5", 200, 1, 20, Me.cmbPayType.Value)
    cmd.Parameters.Append cmd.CreateParameter("p6", 6, 1, , payVal) ' Type 6 = Currency
    cmd.Parameters.Append cmd.CreateParameter("p7", 200, 1, 15, Me.cmbStatus.Value)
    
    cmd.Execute
    conn.Close
    Set cmd = Nothing: Set conn = Nothing
    
    MsgBox "Teacher registered successfully with ID: " & newID, vbInformation, "Saved"
    ResetForm
    LoadTeacherList ""
    Exit Sub

ErrHandler:
    MsgBox "Error saving teacher: " & Err.Description, vbCritical, "Database Error"
    If Not conn Is Nothing Then Set conn = Nothing
End Sub

' ====================================================================
' 3. UPDATE EXISTING TEACHER
' ====================================================================
Private Sub btnUpdate_Click()
    On Error GoTo ErrHandler
    Dim conn As Object, cmd As Object
    Dim payVal As Currency
    Dim confirmUpdate As VbMsgBoxResult
    
    ' Ask for confirmation before updating the record
    confirmUpdate = MsgBox("Are you sure you want to update this record (" & Me.lblTeacherID.Caption & ")?", _
                           vbYesNo + vbQuestion, "Confirm Update")
                           
    If confirmUpdate = vbNo Then Exit Sub

    
    If Trim(Me.txtTeacherName.Value) = "" Then
        MsgBox "Teacher Name cannot be empty.", vbExclamation, "Validation"
        Exit Sub
    End If
    
    If Not IsNumeric(Me.txtPayRate.Value) Or val(Me.txtPayRate.Value) < 0 Then
        MsgBox "Please enter a valid numeric Pay Rate.", vbExclamation, "Invalid Pay Rate"
        Exit Sub
    End If
    
    payVal = CCur(Me.txtPayRate.Value)
    
   
    Set conn = CreateObject("ADODB.Connection")
    conn.Open GetConnString()
    
    Set cmd = CreateObject("ADODB.Command")
    cmd.ActiveConnection = conn
    cmd.CommandText = "UPDATE tblTeachers SET TeacherName=?, Phone=?, Specialization=?, PayType=?, PayRate=?, Status=? " & _
                      "WHERE TeacherID=?"
                      
    cmd.Parameters.Append cmd.CreateParameter("p1", 200, 1, 100, Trim(Me.txtTeacherName.Value))
    cmd.Parameters.Append cmd.CreateParameter("p2", 200, 1, 25, Trim(Me.txtPhone.Value))
    cmd.Parameters.Append cmd.CreateParameter("p3", 200, 1, 100, Trim(Me.txtSpecialization.Value))
    cmd.Parameters.Append cmd.CreateParameter("p4", 200, 1, 20, Me.cmbPayType.Value)
    cmd.Parameters.Append cmd.CreateParameter("p5", 6, 1, , payVal)
    cmd.Parameters.Append cmd.CreateParameter("p6", 200, 1, 15, Me.cmbStatus.Value)
    cmd.Parameters.Append cmd.CreateParameter("p7", 200, 1, 10, Me.lblTeacherID.Caption)
    
    cmd.Execute
    conn.Close
    Set cmd = Nothing: Set conn = Nothing
    
    MsgBox "Teacher record (" & Me.lblTeacherID.Caption & ") updated!", vbInformation, "Updated"
    ResetForm
    LoadTeacherList Me.txtSearch.Value
    Exit Sub

ErrHandler:
    MsgBox "Error updating teacher: " & Err.Description, vbCritical, "Database Error"
    If Not conn Is Nothing Then Set conn = Nothing
End Sub

' ====================================================================
' 4. CLICKING A ROW LOADS TEACHER DATA FOR EDITING
' ====================================================================
Private Sub lstTeachers_Click()
    Dim conn As Object, rs As Object
    Dim selectedID As String
    
    If Me.lstTeachers.ListIndex = -1 Then Exit Sub
    selectedID = Me.lstTeachers.List(Me.lstTeachers.ListIndex, 0)
    
    Set conn = CreateObject("ADODB.Connection")
    conn.Open GetConnString()
    Set rs = conn.Execute("SELECT * FROM tblTeachers WHERE TeacherID = '" & selectedID & "'")
    
    If Not rs.EOF Then
        Me.lblTeacherID.Caption = rs("TeacherID")
        Me.txtTeacherName.Value = rs("TeacherName") & ""
        Me.txtPhone.Value = rs("Phone") & ""
        Me.txtSpecialization.Value = rs("Specialization") & ""
        Me.cmbPayType.Value = rs("PayType") & ""
        Me.txtPayRate.Value = Format(rs("PayRate"), "0.00")
        Me.cmbStatus.Value = rs("Status") & ""
        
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
    LoadTeacherList Trim(Me.txtSearch.Value)
End Sub

Private Sub btnClear_Click()
    ResetForm
End Sub

Private Sub ResetForm()
    Me.lblTeacherID.Caption = GenerateMasterID("tblTeachers", "TeacherID", "T")
    Me.txtTeacherName.Value = ""
    Me.txtPhone.Value = ""
    Me.txtSpecialization.Value = ""
    Me.cmbPayType.Value = "Hourly"
    Me.txtPayRate.Value = "0.00"
    Me.cmbStatus.Value = "Active"
    
    Me.btnSave.Enabled = True
    Me.btnUpdate.Enabled = False
    Me.lstTeachers.ListIndex = -1
End Sub

Private Sub LoadTeacherList(ByVal searchText As String)
    Dim conn As Object, rs As Object
    Dim sql As String, safeSearch As String
    Dim rowIdx As Long
    
    Me.lstTeachers.Clear
    safeSearch = Replace(searchText, "'", "''")
    
    Set conn = CreateObject("ADODB.Connection")
    conn.Open GetConnString()
    
    sql = "SELECT TeacherID, TeacherName, Phone, Specialization, PayType, PayRate, Status FROM tblTeachers "
    If safeSearch <> "" Then
        sql = sql & "WHERE TeacherName LIKE '%" & safeSearch & "%' OR TeacherID LIKE '%" & safeSearch & "%' OR Specialization LIKE '%" & safeSearch & "%' "
    End If
    sql = sql & "ORDER BY TeacherID DESC"
    
    Set rs = conn.Execute(sql)
    rowIdx = 0
    Do While Not rs.EOF
        Me.lstTeachers.AddItem rs("TeacherID")
        Me.lstTeachers.List(rowIdx, 1) = rs("TeacherName") & ""
        Me.lstTeachers.List(rowIdx, 2) = rs("Phone") & ""
        Me.lstTeachers.List(rowIdx, 3) = rs("Specialization") & ""
        Me.lstTeachers.List(rowIdx, 4) = rs("PayType") & " ($" & Format(rs("PayRate"), "0.00") & ")"
        Me.lstTeachers.List(rowIdx, 5) = rs("Status") & ""
        rowIdx = rowIdx + 1
        rs.MoveNext
    Loop
    
    rs.Close: conn.Close
    Set rs = Nothing: Set conn = Nothing
End Sub


