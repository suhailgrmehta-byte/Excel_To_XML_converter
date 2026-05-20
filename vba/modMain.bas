Attribute VB_Name = "modMain"
Option Explicit

Public Sub InitSystem()
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    On Error GoTo EH
    EnsureSheets
    LogAudit "SYSTEM", "InitSystem", "Initialization completed"
Done:
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    Exit Sub
EH:
    LogError "CRITICAL", "InitSystem", Err.Description
    Resume Done
End Sub

Private Sub EnsureSheets()
    Dim arr, i As Long
    arr = Array("Dashboard", "Raw_2B_Data", "Processed_Data", "COA_Master", "Vendor_Master", "Ledger_Mapping", "Voucher_Output", "Tally_XML", "Error_Log", "GST_Validation", "Reconciliation", "Config", "Audit_Log", "ITC_Report", "Summary", "User_Settings")
    For i = LBound(arr) To UBound(arr)
        If Not SheetExists(CStr(arr(i))) Then Worksheets.Add(After:=Sheets(Sheets.Count)).Name = CStr(arr(i))
    Next i
End Sub

Public Function SheetExists(ByVal sName As String) As Boolean
    On Error Resume Next
    SheetExists = Not Worksheets(sName) Is Nothing
    On Error GoTo 0
End Function
