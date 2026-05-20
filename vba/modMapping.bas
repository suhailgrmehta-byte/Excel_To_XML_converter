Attribute VB_Name = "modMapping"
Option Explicit

Public Function SuggestExpenseLedger(ByVal vendor As String, ByVal desc As String) As String
    Dim t As String: t = LCase$(vendor & " " & desc)
    If InStr(t, "fuel") > 0 Then SuggestExpenseLedger = "Diesel Expense": Exit Function
    If InStr(t, "amazon") > 0 Then SuggestExpenseLedger = "Office Expenses": Exit Function
    If InStr(t, "hotel") > 0 Then SuggestExpenseLedger = "Travelling Expense": Exit Function
    If InStr(t, "freight") > 0 Then SuggestExpenseLedger = "Freight Inward": Exit Function
    SuggestExpenseLedger = "Suspense Purchase Mapping"
End Function
