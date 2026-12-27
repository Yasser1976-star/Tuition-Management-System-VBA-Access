VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmPayments 
   Caption         =   "Tuition Management System - Fee Collection & Payments"
   ClientHeight    =   8700.001
   ClientLeft      =   108
   ClientTop       =   456
   ClientWidth     =   13788
   OleObjectBlob   =   "frmPayments.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmPayments"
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

Private Sub btnPrintPDF_Click()



    Dim selectedPayID As String

    If Me.lstPayments.ListIndex = -1 Then
        MsgBox "Please click on a payment in the list below first.", vbExclamation, "No Payment Selected"
        Exit Sub
    End If

    ' Grab the Receipt ID (Column 0) from the selected row and export PDF
    selectedPayID = Me.lstPayments.List(Me.lstPayments.ListIndex, 0)
    GenerateReceiptPDF selectedPayID

End Sub

' ====================================================================
' 1. INITIALIZE FORM: Load Students, Billing Months & Recent Payments
' ====================================================================
Private Sub UserForm_Initialize()
    Dim m As Integer
    
    ' Populate Billing Months (Current year & next year in YYYY-MM format)
    With Me.cmbBillingMonth
        .Clear
        For m = -1 To 12
            .AddItem Format(DateAdd("m", m, Date), "yyyy-mm")
        Next m
        .Value = Format(Date, "yyyy-mm")
    End With
    
    ' Populate Payment Methods (Brunei common methods)
    With Me.cmbMethod
        .Clear
        .AddItem "Cash"
        .AddItem "BIBD Transfer"
        .AddItem "Baiduri Transfer"
        .AddItem "Other"
        .Value = "Cash"
    End With
    
    ' Configure ListBox (PaymentID, Student, Subject, Month, Paid, Method, Date)
    With Me.lstPayments
        .ColumnCount = 7
        .ColumnWidths = "85;115;110;55;55;105;65"
    End With
    
    LoadEnrolledStudents
    ResetForm
    LoadPaymentList ""
    
        ' ====================================================================
    ' TOOLTIPS (ControlTipText) FOR ALL CONTROLS ON PAYMENT'S MENU
    ' ====================================================================
    ' Input & Display Fields
    Me.lblPaymentID.ControlTipText = "Auto-generated daily Receipt / Payment ID (Read-Only)"
    Me.cmbStudent.ControlTipText = "Select an active student to load their enrolled subjects"
    Me.cmbClassroom.ControlTipText = "Select the enrolled subject being paid for (auto-fills monthly fee)"
    Me.cmbBillingMonth.ControlTipText = "Select the billing month for this tuition fee (e.g., 2026-12)"
    Me.cmbMethod.ControlTipText = "Select how the parent paid (Cash, BIBD Transfer, Baiduri, or Other)"
    Me.txtFeeAmount.ControlTipText = "Standard monthly course fee in BND (Auto-filled)"
    Me.txtDiscount.ControlTipText = "Enter any discount amount in BND (enter 0.00 if none)"
    Me.txtDiscountReason.ControlTipText = "Enter an optional note for the discount (e.g., Sibling 10%)"
    Me.lblAmountPaid.ControlTipText = "Final net amount collected in BND (Course Fee minus Discount)"
    
    ' Action Buttons
    Me.btnSave.ControlTipText = "Save this payment record to the database and generate a PDF receipt"
    Me.btnPrintPDF.ControlTipText = "Generate and open a PDF receipt for the selected payment in the list"
    Me.btnClear.ControlTipText = "Clear all fields and reset for a new payment entry"
    Me.btnExit.ControlTipText = "Close the Fee Collection & Payments form"
    
    ' Search & ListBox
    Me.txtSearch.ControlTipText = "Type a Receipt ID, Student Name, or Billing Month to filter the list below"
    Me.lstPayments.ControlTipText = "Click any payment row to select it for PDF receipt reprinting"

End Sub

' Loads only students who have at least 1 active enrollment
Private Sub LoadEnrolledStudents()
    Dim conn As Object, rs As Object
    Me.cmbStudent.Clear
    Set conn = CreateObject("ADODB.Connection")
    conn.Open GetConnString()
    
    Set rs = conn.Execute("SELECT DISTINCT S.StudentID, S.FullName FROM (tblStudents AS S " & _
                          "INNER JOIN tblEnrollments AS E ON S.StudentID = E.StudentID) " & _
                          "WHERE E.[Status] = 'Active' ORDER BY S.FullName ASC")
    Do While Not rs.EOF
        Me.cmbStudent.AddItem rs.Fields(0).Value & " - " & rs.Fields(1).Value
        rs.MoveNext
    Loop
    rs.Close: conn.Close
    Set rs = Nothing: Set conn = Nothing
End Sub

' ====================================================================
' 2. DYNAMIC DROPDOWN: Selecting a Student Loads Their Enrolled Classes
' ====================================================================
Private Sub cmbStudent_Change()
    Dim conn As Object, rs As Object
    Dim sID As String
    
    Me.cmbClassroom.Clear
    Me.txtFeeAmount.Value = "0.00"
    CalculateTotal
    
    If Me.cmbStudent.ListIndex = -1 Then Exit Sub
    sID = Trim(Split(Me.cmbStudent.Value, "-")(0))
    
    Set conn = CreateObject("ADODB.Connection")
    conn.Open GetConnString()
    
    Set rs = conn.Execute("SELECT C.ClassroomID, C.SubjectName, C.MonthlyFee " & _
                          "FROM (tblEnrollments AS E INNER JOIN tblClassrooms AS C ON E.ClassroomID = C.ClassroomID) " & _
                          "WHERE E.StudentID = '" & sID & "' AND E.[Status] = 'Active' ORDER BY C.SubjectName ASC")
    Do While Not rs.EOF
        Me.cmbClassroom.AddItem rs.Fields(0).Value & " - " & rs.Fields(1).Value
        rs.MoveNext
    Loop
    rs.Close: conn.Close
    Set rs = Nothing: Set conn = Nothing
End Sub

' Selecting a Class Auto-Fills the Monthly Fee
Private Sub cmbClassroom_Change()
    Dim conn As Object, rs As Object
    Dim cID As String
    
    If Me.cmbClassroom.ListIndex = -1 Then
        Me.txtFeeAmount.Value = "0.00"
        CalculateTotal
        Exit Sub
    End If
    
    cID = Trim(Split(Me.cmbClassroom.Value, "-")(0))
    Set conn = CreateObject("ADODB.Connection")
    conn.Open GetConnString()
    
    Set rs = conn.Execute("SELECT MonthlyFee FROM tblClassrooms WHERE ClassroomID = '" & cID & "'")
    If Not rs.EOF Then
        Me.txtFeeAmount.Value = Format(rs.Fields(0).Value, "0.00")
    End If
    rs.Close: conn.Close
    Set rs = Nothing: Set conn = Nothing
    
    CalculateTotal
End Sub

' Recalculate Final Amount Paid whenever Discount changes
Private Sub txtDiscount_Change()
    CalculateTotal
End Sub

Private Sub CalculateTotal()
    Dim fee As Currency, disc As Currency
    fee = CCur(val(Me.txtFeeAmount.Value))
    disc = CCur(val(Me.txtDiscount.Value))
    If disc < 0 Then disc = 0
    If disc > fee Then disc = fee
    
    Me.lblAmountPaid.Caption = Format(fee - disc, "0.00")
    
End Sub

' ====================================================================
' 3. SAVE PAYMENT (Generates 20261210P001 & Blocks Duplicate Months)
' ====================================================================
Private Sub btnSave_Click()
    Dim conn As Object, cmd As Object, rsCheck As Object
    Dim newID As String, sID As String, cID As String, bMonth As String
    Dim feeVal As Currency, discVal As Currency, paidVal As Currency
    
    If Me.cmbStudent.ListIndex = -1 Or Me.cmbClassroom.ListIndex = -1 Or Me.cmbBillingMonth.Value = "" Then
        MsgBox "Please select a Student, Classroom, and Billing Month.", vbExclamation, "Missing Information"
        Exit Sub
    End If
    
    sID = Trim(Split(Me.cmbStudent.Value, "-")(0))
    cID = Trim(Split(Me.cmbClassroom.Value, "-")(0))
    bMonth = Trim(Me.cmbBillingMonth.Value)
    feeVal = CCur(Me.txtFeeAmount.Value)
    discVal = CCur(val(Me.txtDiscount.Value))
    paidVal = CCur(Me.lblAmountPaid.Caption)

    
    On Error GoTo ErrHandler
    Set conn = CreateObject("ADODB.Connection")
    conn.Open GetConnString()
    
    ' Prevent double-charging the same student for the same subject & billing month
    Set rsCheck = conn.Execute("SELECT PaymentID FROM tblPayments WHERE StudentID='" & sID & "' AND ClassroomID='" & cID & "' AND BillingMonth='" & bMonth & "'")
    If Not rsCheck.EOF Then
        MsgBox "Payment for " & bMonth & " has already been recorded (" & rsCheck.Fields(0).Value & ").", vbExclamation, "Already Paid"
        rsCheck.Close: conn.Close
        Exit Sub
    End If
    rsCheck.Close
    
    ' Generate Daily Transaction ID: YYYYMMDDP001
    newID = GenerateDailyTxID("tblPayments", "PaymentID", "P")
    
    Set cmd = CreateObject("ADODB.Command")
    cmd.ActiveConnection = conn
    cmd.CommandText = "INSERT INTO tblPayments (PaymentID, StudentID, ClassroomID, BillingMonth, FeeAmount, DiscountAmount, DiscountReason, AmountPaid, PaymentDate, PaymentMethod) " & _
                      "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)"
                      
    cmd.Parameters.Append cmd.CreateParameter("p1", 200, 1, 15, newID)
    cmd.Parameters.Append cmd.CreateParameter("p2", 200, 1, 10, sID)
    cmd.Parameters.Append cmd.CreateParameter("p3", 200, 1, 10, cID)
    cmd.Parameters.Append cmd.CreateParameter("p4", 200, 1, 20, bMonth)
    cmd.Parameters.Append cmd.CreateParameter("p5", 6, 1, , feeVal)
    cmd.Parameters.Append cmd.CreateParameter("p6", 6, 1, , discVal)
    cmd.Parameters.Append cmd.CreateParameter("p7", 200, 1, 50, Trim(Me.txtDiscountReason.Value))
    cmd.Parameters.Append cmd.CreateParameter("p8", 6, 1, , paidVal)
    cmd.Parameters.Append cmd.CreateParameter("p9", 7, 1, , Date)
    cmd.Parameters.Append cmd.CreateParameter("p10", 200, 1, 20, Me.cmbMethod.Value)
    
    cmd.Execute
    conn.Close
    Set cmd = Nothing: Set conn = Nothing
    
    MsgBox "Payment recorded successfully! Receipt ID: " & newID, vbInformation, "Payment Saved"
    
    ' Automatically generate and open the PDF receipt!
    GenerateReceiptPDF newID
    
    
    ResetForm
    LoadPaymentList ""
    Exit Sub

ErrHandler:
    MsgBox "Error saving payment: " & Err.Description, vbCritical, "Database Error"
    If Not conn Is Nothing Then Set conn = Nothing
End Sub

' ====================================================================
' 4. SEARCH & HELPER ROUTINES
' ====================================================================
Private Sub txtSearch_Change()
    LoadPaymentList Trim(Me.txtSearch.Value)
End Sub

Private Sub btnClear_Click()
    ResetForm
End Sub

Private Sub ResetForm()
     
    Me.lblPaymentID.Caption = GenerateDailyTxID("tblPayments", "PaymentID", "P")
    Me.cmbStudent.ListIndex = -1
    Me.cmbClassroom.Clear
    Me.cmbBillingMonth.Value = Format(Date, "yyyy-mm")
    Me.txtFeeAmount.Value = "0.00"
    Me.txtDiscount.Value = "0.00"
    Me.txtDiscountReason.Value = ""
     Me.lblAmountPaid.Caption = "0.00"
    Me.cmbMethod.Value = "Cash"
End Sub

Private Sub LoadPaymentList(ByVal searchText As String)
    Dim conn As Object, rs As Object
    Dim sql As String, safeSearch As String
    Dim rowIdx As Long
    
    On Error GoTo ErrHandler
    Me.lstPayments.Clear
    safeSearch = Replace(searchText, "'", "''")
    
    Set conn = CreateObject("ADODB.Connection")
    conn.Open GetConnString()
    
    sql = "SELECT P.PaymentID, S.FullName, C.SubjectName, P.BillingMonth, P.AmountPaid, P.PaymentMethod, P.PaymentDate " & _
          "FROM ((tblPayments AS P INNER JOIN tblStudents AS S ON P.StudentID = S.StudentID) " & _
          "INNER JOIN tblClassrooms AS C ON P.ClassroomID = C.ClassroomID) "
          
    If safeSearch <> "" Then
        sql = sql & "WHERE S.FullName LIKE '%" & safeSearch & "%' OR P.PaymentID LIKE '%" & safeSearch & "%' OR P.BillingMonth LIKE '%" & safeSearch & "%' "
    End If
    sql = sql & "ORDER BY P.PaymentID DESC"
    
    Set rs = conn.Execute(sql)
    rowIdx = 0
    Do While Not rs.EOF
        Me.lstPayments.AddItem rs.Fields(0).Value & ""
        Me.lstPayments.List(rowIdx, 1) = rs.Fields(1).Value & ""
        Me.lstPayments.List(rowIdx, 2) = rs.Fields(2).Value & ""
        Me.lstPayments.List(rowIdx, 3) = rs.Fields(3).Value & ""
        Me.lstPayments.List(rowIdx, 4) = "$" & Format(rs.Fields(4).Value, "0.00")
        Me.lstPayments.List(rowIdx, 5) = rs.Fields(5).Value & ""
        Me.lstPayments.List(rowIdx, 6) = Format(rs.Fields(6).Value, "dd-mmm-yyyy")
        rowIdx = rowIdx + 1
        rs.MoveNext
    Loop
    
    rs.Close: conn.Close
    Set rs = Nothing: Set conn = Nothing
    Exit Sub

ErrHandler:
    MsgBox "LoadPaymentList Error (" & Err.Number & "): " & Err.Description, vbCritical, "Error"
    If Not conn Is Nothing Then Set conn = Nothing
End Sub


