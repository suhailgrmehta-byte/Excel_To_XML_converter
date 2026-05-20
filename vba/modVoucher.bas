Attribute VB_Name = "modVoucher"
Option Explicit

Public Sub GenerateVouchers()
    Dim ws As Worksheet, outWs As Worksheet, lastRow As Long, i As Long, n As Long
    Set ws = Worksheets("Processed_Data")
    Set outWs = Worksheets("Voucher_Output")
    outWs.Cells.Clear
    outWs.Range("A1:L1").Value = Array("Date", "VoucherType", "VoucherNo", "Party", "PurchaseLedger", "Taxable", "CGST", "SGST", "IGST", "RoundOff", "Narration", "Reference")
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    n = 2
    For i = 2 To lastRow
        outWs.Cells(n, 1).Value = ws.Cells(i, 4).Value
        outWs.Cells(n, 2).Value = "Purchase"
        outWs.Cells(n, 3).Value = "PUR-" & Format$(n - 1, "000000")
        outWs.Cells(n, 4).Value = ws.Cells(i, 2).Value
        outWs.Cells(n, 5).Value = SuggestExpenseLedger(ws.Cells(i, 2).Value, "")
        outWs.Cells(n, 6).Value = ws.Cells(i, 5).Value
        outWs.Cells(n, 7).Value = ws.Cells(i, 6).Value
        outWs.Cells(n, 8).Value = ws.Cells(i, 7).Value
        outWs.Cells(n, 9).Value = ws.Cells(i, 8).Value
        outWs.Cells(n, 10).Value = 0
        outWs.Cells(n, 11).Value = "Auto posted from GSTR-2B"
        outWs.Cells(n, 12).Value = ws.Cells(i, 3).Value
        n = n + 1
    Next i
End Sub
