Attribute VB_Name = "modAudit"
Option Explicit

Public Sub LogAudit(ByVal userName As String, ByVal actionName As String, ByVal details As String)
    Dim ws As Worksheet, n As Long
    Set ws = Worksheets("Audit_Log")
    n = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
    ws.Cells(n, 1).Value = Now
    ws.Cells(n, 2).Value = userName
    ws.Cells(n, 3).Value = actionName
    ws.Cells(n, 4).Value = details
End Sub

Public Sub LogError(ByVal severity As String, ByVal moduleName As String, ByVal msg As String)
    Dim ws As Worksheet, n As Long
    Set ws = Worksheets("Error_Log")
    n = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
    ws.Cells(n, 1).Value = Now
    ws.Cells(n, 2).Value = severity
    ws.Cells(n, 3).Value = moduleName
    ws.Cells(n, 4).Value = msg
End Sub
