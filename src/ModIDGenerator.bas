Attribute VB_Name = "ModIDGenerator"
Option Explicit

' 1. Generates Master IDs: S0001, T0001, C0001
Public Function GenerateMasterID(ByVal tableName As String, ByVal idColumn As String, ByVal prefix As String) As String
    Dim conn As Object, rs As Object
    Dim sql As String, lastID As String
    Dim nextNum As Long
    
    Set conn = CreateObject("ADODB.Connection")
    conn.Open GetConnString()
    
    sql = "SELECT MAX(" & idColumn & ") AS MaxID FROM " & tableName & " WHERE " & idColumn & " LIKE '" & prefix & "%'"
    Set rs = conn.Execute(sql)
    
    If IsNull(rs("MaxID")) Then
        nextNum = 1
    Else
        lastID = rs("MaxID")
        nextNum = CLng(Mid(lastID, Len(prefix) + 1)) + 1
    End If
    
    rs.Close: conn.Close
    Set rs = Nothing: Set conn = Nothing
    
    GenerateMasterID = prefix & Format(nextNum, "0000")
End Function

' 2. Generates Daily Transaction IDs: 20261204E001, 20261204P001, 20261204A001
' Generates Daily Transaction IDs:
' - Payments:    TMS/20261222/P001
' - Enrollments: TMS/20261222/E001
' - Attendance:  TMS/20261222/A001
Public Function GenerateDailyTxID(ByVal tableName As String, ByVal idColumn As String, ByVal txCode As String) As String
    Dim conn As Object, rs As Object
    Dim sql As String, fullPrefix As String, lastID As String
    Dim nextNum As Long
    
    fullPrefix = SCHOOL_PREFIX & "/" & Format(Date, "yyyymmdd") & "/" & UCase(txCode)
    
    Set conn = CreateObject("ADODB.Connection")
    conn.Open GetConnString()
    
    sql = "SELECT MAX(" & idColumn & ") AS MaxID FROM " & tableName & " WHERE " & idColumn & " LIKE '" & fullPrefix & "%'"
    Set rs = conn.Execute(sql)
    
    If IsNull(rs("MaxID")) Then
        nextNum = 1
    Else
        lastID = rs("MaxID")
        nextNum = CLng(Mid(lastID, Len(fullPrefix) + 1)) + 1
    End If
    
    rs.Close: conn.Close
    Set rs = Nothing: Set conn = Nothing
    
    GenerateDailyTxID = fullPrefix & Format(nextNum, "000")
End Function

