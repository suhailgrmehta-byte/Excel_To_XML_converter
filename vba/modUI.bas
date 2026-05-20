Attribute VB_Name = "modUI"
Option Explicit
Public Sub UI_Import2B(): ImportCSVToSheet "Raw_2B_Data": End Sub
Public Sub UI_ImportCOA(): ImportCSVToSheet "COA_Master": End Sub
Public Sub UI_Validate(): ValidateProcessedData: End Sub
Public Sub UI_CreateLedgers(): MsgBox "Ledger creation queued." : End Sub
Public Sub UI_GenerateVouchers(): GenerateVouchers: End Sub
Public Sub UI_ExportXML(): ExportTallyXML: End Sub
Public Sub UI_OpenErrorLog(): Worksheets("Error_Log").Activate: End Sub
Public Sub UI_Reconcile(): Worksheets("Reconciliation").Activate: End Sub
Public Sub UI_GenerateSummary(): Worksheets("Summary").Activate: End Sub
Public Sub UI_ResetData(): Worksheets("Raw_2B_Data").Cells.Clear: Worksheets("Processed_Data").Cells.Clear: End Sub
Public Sub UI_Backup(): BackupWorkbook: End Sub
Public Sub UI_ImportTallyLedgers(): ImportCSVToSheet "Vendor_Master": End Sub
