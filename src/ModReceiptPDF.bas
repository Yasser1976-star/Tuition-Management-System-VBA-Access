Attribute VB_Name = "ModReceiptPDF"
Option Explicit

Public Sub GenerateReceiptPDF(ByVal payID As String)
    Dim conn As Object, rs As Object
    Dim ws As Worksheet
    Dim sql As String, folderPath As String, safeFileName As String, fullPdfPath As String
    
    On Error GoTo ErrHandler
    Set ws = ThisWorkbook.Sheets("Receipt_Template")
    
    ' Fetch full receipt details by joining Payments, Students, and Classrooms
    sql = "SELECT P.PaymentID, P.PaymentDate, S.StudentID, S.FullName, S.ParentName, " & _
          "C.ClassroomID, C.SubjectName, P.BillingMonth, P.FeeAmount, P.DiscountAmount, " & _
          "P.DiscountReason, P.AmountPaid, P.PaymentMethod " & _
          "FROM ((tblPayments AS P INNER JOIN tblStudents AS S ON P.StudentID = S.StudentID) " & _
          "INNER JOIN tblClassrooms AS C ON P.ClassroomID = C.ClassroomID) " & _
          "WHERE P.PaymentID = '" & payID & "'"
          
    Set conn = CreateObject("ADODB.Connection")
    conn.Open GetConnString()
    Set rs = conn.Execute(sql)
    
    If rs.EOF Then
        MsgBox "Receipt record not found: " & payID, vbExclamation, "Not Found"
        rs.Close: conn.Close
        Exit Sub
    End If
    
    ' Populate Receipt_Template cells
    ws.Range("E5").Value = "BTS/" & rs("PaymentID")
    ws.Range("E6").Value = Format(rs("PaymentDate"), "dd-mmm-yyyy")
    ws.Range("B8").Value = rs("StudentID")
    ws.Range("B9").Value = rs("FullName")
    ws.Range("B10").Value = rs("ParentName") & ""
    ws.Range("B13").Value = rs("SubjectName") & " (" & rs("ClassroomID") & ")"
    ws.Range("E7").Value = rs("BillingMonth")
    ws.Range("E13").Value = rs("FeeAmount")
    ws.Range("E14").Value = rs("DiscountAmount")
    ws.Range("B14").Value = rs("DiscountReason") & ""
    ws.Range("E16").Value = rs("AmountPaid")
    ws.Range("B16").Value = rs("PaymentMethod")
    
    rs.Close: conn.Close
    Set rs = Nothing: Set conn = Nothing
    
    ' Auto-create a "Receipts" subfolder inside your Brightgen Tuition School folder
    folderPath = ThisWorkbook.Path & "\Receipts"
    If Dir(folderPath, vbDirectory) = "" Then MkDir folderPath
    
    ' Replace "/" with "_" so Windows allows the filename (e.g., Receipt_BTS_20261215_P001.pdf)
    safeFileName = "Receipt_" & Replace(payID, "/", "_") & ".pdf"
    fullPdfPath = folderPath & "\" & safeFileName
    
    ' Export directly to PDF and open it immediately on screen
    ws.ExportAsFixedFormat Type:=xlTypePDF, _
                           fileName:=fullPdfPath, _
                           Quality:=xlQualityStandard, _
                           IncludeDocProperties:=True, _
                           IgnorePrintAreas:=False, _
                           OpenAfterPublish:=True
    Exit Sub

ErrHandler:
    MsgBox "PDF Generation Error (" & Err.Number & "): " & Err.Description, vbCritical, "PDF Error"
    If Not conn Is Nothing Then Set conn = Nothing
End Sub


