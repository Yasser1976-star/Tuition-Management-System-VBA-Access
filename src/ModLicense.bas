Attribute VB_Name = "ModLicense"
Option Explicit

' ====================================================================
' 1. READS THE WINDOWS C: DRIVE SERIAL NUMBER (8-CHAR HEX MACHINE ID)
' ====================================================================
Public Function GetMachineID() As String
    Dim fso As Object, drv As Object
    Dim serNum As Long
    
    On Error GoTo FallbackID
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set drv = fso.GetDrive("C:")
    serNum = drv.SerialNumber
    
    ' Converts the drive serial number into an 8-character uppercase Hex ID (e.g., "A4F29C10")
    GetMachineID = Right("00000000" & Hex(serNum), 8)
    Set drv = Nothing: Set fso = Nothing
    Exit Function

FallbackID:
    GetMachineID = "00000000"
End Function

' ====================================================================
' 2. SECRET CHECKSUM COMBINING EXPIRY DATE + PC MACHINE ID
' ====================================================================
Private Function ComputeChecksum(ByVal yyyymmdd As String, ByVal machineID As String) As String
    Dim dNum As Double, pcVal As Double, totalVal As Double
    Dim i As Long, codeVal As Long
    
    dNum = CDbl(yyyymmdd)
    pcVal = 0
    For i = 1 To Len(machineID)
        pcVal = ((pcVal * 31) + Asc(Mid(machineID, i, 1))) Mod 100000
    Next i
    
    totalVal = (dNum * 17) + pcVal + 94821
    codeVal = CLng(totalVal - (Int(totalVal / 899) * 899)) + 100
    ComputeChecksum = Format(codeVal, "0000")
End Function

' ====================================================================
' 3. VALIDATES KEY FORMAT, MACHINE ID MATCH, AND CHECKSUM
' ====================================================================
Public Function IsValidLicenseKey(ByVal fullKey As String, ByRef outExpiry As Date) As Boolean
    Dim parts() As String
    Dim dateStr As String, keyMachineID As String, currentPC As String
    
    On Error GoTo InvalidKey
    fullKey = UCase(Trim(fullKey))
    parts = Split(fullKey, "-")
    
    ' Must follow exact format: YNQ-YYYYMMDD-MACHINEID-XXXX
    If UBound(parts) <> 3 Then GoTo InvalidKey
    If parts(0) <> "YNQ" Or Len(parts(1)) <> 8 Or Len(parts(2)) <> 8 Or Len(parts(3)) <> 4 Then GoTo InvalidKey
    
    dateStr = parts(1)
    keyMachineID = parts(2)
    currentPC = GetMachineID()
    
    ' Reject immediately if copied onto a different computer
    If keyMachineID <> currentPC Then GoTo InvalidKey
    
    ' Reject if checksum does not match both the date and Machine ID
    If parts(3) <> ComputeChecksum(dateStr, keyMachineID) Then GoTo InvalidKey
    
    outExpiry = DateSerial(CInt(Left(dateStr, 4)), CInt(Mid(dateStr, 5, 2)), CInt(Right(dateStr, 2)))
    IsValidLicenseKey = True
    Exit Function

InvalidKey:
    IsValidLicenseKey = False
End Function

' ====================================================================
' 4. STARTUP CHECK & ACTIVATION PROMPT
' ====================================================================
Public Sub CheckLicenseOnStartup()
    Dim conn As Object, rs As Object
    Dim currentKey As String, newKey As String, myPC As String
    Dim expiryDt As Date
    Dim daysLeft As Long
    
    ' Demo Mode: Bypass hardware lock for GitHub portfolio reviewers
    
    Exit Sub
    
    myPC = GetMachineID()
    
    Set conn = CreateObject("ADODB.Connection")
    conn.Open GetConnString()
    Set rs = conn.Execute("SELECT LicenseKey FROM tblConfig WHERE ConfigID = 1")
    
    If Not rs.EOF Then currentKey = rs.Fields(0).Value & ""
    rs.Close
    
    If Not IsValidLicenseKey(currentKey, expiryDt) Or Date > expiryDt Then
        newKey = InputBox("Your Younique Tuition System license is unactivated, expired, or not registered to this PC." & vbCrLf & vbCrLf & _
                          "Your PC Machine ID:  " & myPC & vbCrLf & _
                          "(WhatsApp this Machine ID to Younique to receive your License Key)" & vbCrLf & vbCrLf & _
                          "Enter License Key (YNQ-YYYYMMDD-" & myPC & "-XXXX):", _
                          "Younique PC License Activation")
                          
        If IsValidLicenseKey(newKey, expiryDt) And Date <= expiryDt Then
            conn.Execute "UPDATE tblConfig SET LicenseKey = '" & UCase(Trim(newKey)) & "' WHERE ConfigID = 1"
            MsgBox "License activated for PC [" & myPC & "]!" & vbCrLf & _
                   "Valid until: " & Format(expiryDt, "dd-mmm-yyyy"), vbInformation, "Younique"
        Else
            MsgBox "Invalid License Key or unauthorized PC. The application will now close.", vbCritical, "Access Denied"
            conn.Close
            ThisWorkbook.Close SaveChanges:=False
            Exit Sub
        End If
    Else
        daysLeft = DateDiff("d", Date, expiryDt)
        If daysLeft <= 30 Then
            MsgBox "Reminder: Your Younique license expires in " & daysLeft & " day(s) (" & Format(expiryDt, "dd-mmm-yyyy") & ").", _
                   vbInformation, "Renewal Notice"
        End If
    End If
    
    conn.Close
    Set rs = Nothing: Set conn = Nothing
End Sub


