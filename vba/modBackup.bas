Attribute VB_Name = "modBackup"
Option Explicit

Public Sub BackupWorkbook()
    Dim p As String
    p = ThisWorkbook.Path & "\backup_" & Format$(Now, "yyyymmdd_hhnnss") & ".xlsm"
    ThisWorkbook.SaveCopyAs p
    LogAudit Environ$("Username"), "Backup", p
End Sub
