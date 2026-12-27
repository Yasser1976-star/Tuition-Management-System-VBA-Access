VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ThisWorkbook"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Private Sub Workbook_Open()

    Dim expiryDate As Date
    Dim daysLeft As Long
    
    ' Set client's specific 1-year renewal date (e.g., 1 year from installation)
    expiryDate = DateSerial(2027, 12, 31)
    daysLeft = DateDiff("d", Date, expiryDate)
    
    If daysLeft < 0 Then
        MsgBox "Your Younique Tuition System annual license expired on " & Format(expiryDate, "dd-mmm-yyyy") & "." & vbCrLf & vbCrLf & _
               "Please contact Younique to renew your license key.", vbCritical, "License Expired"
        ' Optional: Disable Ribbon buttons or close workbook if unpaid past grace period
        ThisWorkbook.Close SaveChanges:=False
    ElseIf daysLeft <= 30 Then
        MsgBox "Reminder: Your Younique support & license renews in " & daysLeft & " day(s) (" & Format(expiryDate, "dd-mmm-yyyy") & ").", _
               vbInformation, "Renewal Notice"
    End If



    CheckLicenseOnStartup


End Sub
