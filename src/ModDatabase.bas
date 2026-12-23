Attribute VB_Name = "ModDatabase"
Option Explicit

' ====================================================================
' DATABASE CONFIGURATION (Update DB_PASS to actual Access password)
' ====================================================================
Public Const DB_FILENAME As String = "GitHubTuitionDB.accdb"
Public Const DB_PASSWORD As String = ""
Public Const SCHOOL_PREFIX As String = "TMS" ' Change per client (e.g., "TMS", "ABC")


' Returns the connection string pointing to the same folder as this Excel file
Public Function GetConnString() As String
  If DB_PASSWORD = "" Then
        GetConnString = "Provider=Microsoft.ACE.OLEDB.12.0;" & _
                        "Data Source=" & ThisWorkbook.Path & "\" & DB_FILENAME & ";" & _
                        "Persist Security Info=False;"
    Else
        GetConnString = "Provider=Microsoft.ACE.OLEDB.12.0;" & _
                        "Data Source=" & ThisWorkbook.Path & "\" & DB_FILENAME & ";" & _
                        "Jet OLEDB:Database Password=" & DB_PASSWORD & ";"
    End If
End Function

' Run this Sub (press F5) to verify Excel can connect to TuitionDB.accdb
Public Sub TestDatabaseConnection()
    Dim conn As Object
    On Error GoTo ErrHandler
    
    Set conn = CreateObject("ADODB.Connection")
    conn.Open GetConnString()
    
    MsgBox "Success! Connected to " & DB_FILENAME & " cleanly.", vbInformation, "Tuition Management System"
    
    conn.Close
    Set conn = Nothing
    Exit Sub

ErrHandler:
    MsgBox "Connection Failed!" & vbCrLf & vbCrLf & _
           "Error: " & Err.Description & vbCrLf & _
           "Tip: Check DB_PASSWORD, make sure Access is closed, and verify file extension (.accdb).", _
           vbCritical, "Connection Error"
    If Not conn Is Nothing Then Set conn = Nothing
End Sub


