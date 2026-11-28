Attribute VB_Name = "modLoanPayment"
' ============================================================
' modLoanPayment
' Loan account helper: removing a loan's amortization, escrow and
' split lines when the loan account is deleted
' ============================================================

Option Explicit

' ============================================================
' CASCADE DELETE FOR LOAN ACCOUNTS
' ============================================================

Public Sub DeleteLoanRelatedData(accountID As String)
    ' Deletes amortization, escrow, and split template data for a loan account
    ' Called when deleting a loan account. An error is printed and passed on
    ' to the caller, after this routine's batch is closed, so the caller
    ' stops there and reports it.

    Dim tbl As ListObject
    Dim i As Long
    Dim errNum As Long
    Dim errDesc As String
    Dim batchOpen As Boolean

    batchOpen = False
    On Error GoTo DeleteFail
    modFinance.BeginBatch
    batchOpen = True

    ' Delete amortization rows (read once, removed in blocks)
    modAmortization.DeleteAmortizationForAccount accountID

    ' Delete escrow items
    Set tbl = modFinance.GetTable("tbl_EscrowItems")
    If Not tbl Is Nothing Then
        For i = tbl.ListRows.count To 1 Step -1
            If modFinance.Nz(tbl.ListRows(i).Range.Cells(1, tbl.ListColumns("AccountID").Index).Value, "") = accountID Then
                tbl.ListRows(i).Delete
            End If
        Next i
    End If

    ' Delete scheduled transactions linked to this loan
    Set tbl = modFinance.GetTable(modFinance.TBL_SCHEDULED)
    If Not tbl Is Nothing Then
        For i = tbl.ListRows.count To 1 Step -1
            If modFinance.Nz(tbl.ListRows(i).Range.Cells(1, tbl.ListColumns("LinkedDebtAccountID").Index).Value, "") = accountID Then
                ' Also delete split templates for this schedule
                Dim schedID As String
                schedID = modFinance.Nz(tbl.ListRows(i).Range.Cells(1, tbl.ListColumns("ScheduleID").Index).Value, "")
                If schedID <> "" Then DeleteSplitTemplatesForSchedule schedID
                tbl.ListRows(i).Delete
            End If
        Next i
    End If

    batchOpen = False
    modFinance.EndBatch
    Exit Sub

DeleteFail:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "DeleteLoanRelatedData error: " & errNum & " - " & errDesc & _
                "; the loan's data is partly removed."
    If batchOpen Then modFinance.EndBatch
    Err.Raise errNum, "DeleteLoanRelatedData", errDesc
End Sub

Private Sub DeleteSplitTemplatesForSchedule(scheduleID As String)
    Dim tbl As ListObject
    Dim i As Long

    Set tbl = modFinance.GetTable(modFinance.TBL_SPLIT_TEMPLATES)
    If tbl Is Nothing Then Exit Sub

    For i = tbl.ListRows.count To 1 Step -1
        If modFinance.Nz(tbl.ListRows(i).Range.Cells(1, tbl.ListColumns("ScheduleID").Index).Value, "") = scheduleID Then
            tbl.ListRows(i).Delete
        End If
    Next i
End Sub
