Attribute VB_Name = "modValidation"
Option Explicit

Public Sub ValidateProcessedData()
    Dim ws As Worksheet, lastRow As Long, arr, out(), i As Long
    Set ws = Worksheets("Processed_Data")
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If lastRow < 2 Then Exit Sub
    arr = ws.Range("A1:N" & lastRow).Value2
    ReDim out(1 To UBound(arr, 1) - 1, 1 To 3)
    For i = 2 To UBound(arr, 1)
        out(i - 1, 1) = arr(i, 3) 'invoice
        If Not IsValidGSTIN(CStr(arr(i, 1))) Then
            out(i - 1, 2) = "CRITICAL": out(i - 1, 3) = "Invalid GSTIN"
        Else
            out(i - 1, 2) = "VALID": out(i - 1, 3) = "OK"
        End If
    Next i
    With Worksheets("GST_Validation")
        .Cells.Clear
        .Range("A1:C1").Value = Array("Invoice", "Status", "Message")
        .Range("A2").Resize(UBound(out, 1), 3).Value = out
    End With
End Sub

Public Function IsValidGSTIN(ByVal g As String) As Boolean
    IsValidGSTIN = (Len(g) = 15)
End Function
