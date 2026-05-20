Attribute VB_Name = "modXML"
Option Explicit

Public Sub ExportTallyXML()
    Dim ws As Worksheet, lastRow As Long, i As Long, xml As String, p As String
    Set ws = Worksheets("Voucher_Output")
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    xml = "<ENVELOPE><BODY><IMPORTDATA><REQUESTDATA>"
    For i = 2 To lastRow
        xml = xml & "<TALLYMESSAGE><VOUCHER VCHTYPE='Purchase' ACTION='Create'>"
        xml = xml & "<DATE>" & Format$(ws.Cells(i, 1).Value, "yyyymmdd") & "</DATE>"
        xml = xml & "<VOUCHERNUMBER>" & ws.Cells(i, 3).Value & "</VOUCHERNUMBER>"
        xml = xml & "<PARTYLEDGERNAME>" & ws.Cells(i, 4).Value & "</PARTYLEDGERNAME>"
        xml = xml & "</VOUCHER></TALLYMESSAGE>"
    Next i
    xml = xml & "</REQUESTDATA></IMPORTDATA></BODY></ENVELOPE>"
    p = ThisWorkbook.Path & "\tally_vouchers.xml"
    Open p For Output As #1: Print #1, xml: Close #1
    LogAudit Environ$("Username"), "ExportXML", p
End Sub
