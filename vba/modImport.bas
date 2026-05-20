Attribute VB_Name = "modImport"
Option Explicit

Public Sub ImportCSVToSheet(ByVal targetSheet As String)
    Dim f As Variant, ws As Worksheet
    f = Application.GetOpenFilename("CSV Files (*.csv),*.csv")
    If f = False Then Exit Sub
    Set ws = Worksheets(targetSheet)
    ws.Cells.Clear
    With ws.QueryTables.Add(Connection:="TEXT;" & CStr(f), Destination:=ws.Range("A1"))
        .TextFileCommaDelimiter = True
        .TextFileParseType = xlDelimited
        .Refresh
    End With
    LogAudit Environ$("Username"), "ImportCSV", targetSheet & " <- " & CStr(f)
End Sub
