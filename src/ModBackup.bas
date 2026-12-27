Attribute VB_Name = "ModBackup"
Option Explicit

' ====================================================================
' ONE-CLICK DATABASE BACKUP (Local \Backups\ + Optional External Drive)
' ====================================================================
Public Sub BackupDatabase()
    Dim fso As Object
    Dim srcPath As String, backupDir As String, fileName As String, localBackupPath As String
    Dim extFolder As String
    Dim fd As FileDialog
    
    On Error GoTo ErrHandler
    
    srcPath = ThisWorkbook.Path & "\" & DB_FILENAME
    If Dir(srcPath) = "" Then
        MsgBox "Database file not found at: " & srcPath, vbCritical, "Backup Error"
        Exit Sub
    End If
    
    ' 1. Create \Backups\ subfolder in the same directory if it doesn't exist
    backupDir = ThisWorkbook.Path & "\Backups"
    If Dir(backupDir, vbDirectory) = "" Then MkDir backupDir
    
    ' Build timestamped filename: TuitionDB_Backup_20261222_0115.accdb
    fileName = "TuitionDB_Backup_" & Format(Now, "yyyymmdd_hhnn") & ".accdb"
    localBackupPath = backupDir & "\" & fileName
    
    ' 2. Copy database safely using FileSystemObject
    Set fso = CreateObject("Scripting.FileSystemObject")
    fso.CopyFile srcPath, localBackupPath, True
    
    ' 3. Offer to also copy to an External USB Drive or OneDrive/Google Drive folder
    If MsgBox("Local backup saved successfully:" & vbCrLf & fileName & vbCrLf & vbCrLf & _
              "Would you also like to save a copy to an External USB Drive or Cloud folder?", _
              vbYesNo + vbQuestion, "Backup Completed") = vbYes Then
              
        Set fd = Application.FileDialog(msoFileDialogFolderPicker)
        With fd
            .Title = "Select External USB Drive or Cloud Backup Folder"
            .AllowMultiSelect = False
            If .Show = -1 Then
                extFolder = .SelectedItems(1)
                If Right(extFolder, 1) <> "\" Then extFolder = extFolder & "\"
                fso.CopyFile srcPath, extFolder & fileName, True
                MsgBox "External backup saved to:" & vbCrLf & extFolder & fileName, vbInformation, "External Backup Saved"
            End If
        End With
        Set fd = Nothing
    End If
    
    Set fso = Nothing
    Exit Sub

ErrHandler:
    MsgBox "Backup failed (" & Err.Number & "): " & Err.Description & vbCrLf & _
           "Tip: Make sure MS Access is closed before backing up.", vbCritical, "Backup Error"
    If Not fso Is Nothing Then Set fso = Nothing
End Sub

' Ribbon Callback wrapper if you add a "Backup Database" button to your Ribbon
Public Sub Ribbon_BackupDatabase(control As IRibbonControl)
    BackupDatabase
End Sub


