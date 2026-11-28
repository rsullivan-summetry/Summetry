Attribute VB_Name = "modEscrow"
' ============================================================
' modEscrow
' Escrow Item Management Utilities
' ============================================================
' Functions:
'   - GetEscrowItemsForAccount: Returns collection of escrow items
'   - LatestEscrowItems: The items a loan pays from now on
'   - EscrowItemInEffect: Whether one item applies to a payment's date
'   - EscrowTotalOn: The total of the items that apply on one date
'   - AddEscrowItem: Adds new escrow item
'   - UpdateEscrowItem: Updates existing escrow item
'
' Each item applies between its EffectiveDate (blank: from the start)
' and its EndDate (blank: no end). A change of escrow made in the Loan
' Wizard from a date ends the items in use the day before it and adds the
' new ones from that date, so payments due before it keep their escrow.
' ============================================================

Option Explicit

' ============================================================
' GET ESCROW ITEMS
' ============================================================

Public Function GetEscrowItemsForAccount(accountID As String, _
                                          Optional activeOnly As Boolean = True, _
                                          Optional asOf As Variant) As Collection
    ' Returns a Collection of Dictionary objects with escrow item details
    ' Each Dictionary contains: EscrowItemID, Description, CategoryID,
    '   CategoryName, MonthlyAmount, AnnualAmount, EffectiveDate, EndDate,
    '   IsActive, SortOrder
    ' activeOnly lists only the items that apply to a payment due on asOf
    ' (today when asOf is not a date): EscrowItemInEffect.

    Dim ws As Worksheet, tbl As ListObject
    Dim i As Long
    Dim result As Collection
    Dim item As Object
    Dim isActive As Boolean
    Dim effectiveDate As Date
    Dim rawDate As Variant
    Dim endDate As Variant
    Dim includeItem As Boolean
    Dim onDate As Date

    Set result = New Collection
    Set GetEscrowItemsForAccount = result

    onDate = Date
    If Not IsMissing(asOf) Then
        If IsDate(asOf) Then onDate = CDate(asOf)
    End If

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("data_escrow")
    Set tbl = ws.ListObjects("tbl_EscrowItems")
    On Error GoTo 0

    If tbl Is Nothing Then Exit Function

    For i = 1 To tbl.ListRows.count
        With tbl.ListRows(i).Range
            If Nz(.Cells(1, tbl.ListColumns("AccountID").Index).Value, "") = accountID Then

                isActive = modFinance.IsYesOrTrue(Nz(.Cells(1, tbl.ListColumns("IsActive").Index).Value, True))
                ' A blank effective date means in effect from the start; text
                ' that is not a date, or an error value, is taken the same way
                rawDate = Nz(.Cells(1, tbl.ListColumns("EffectiveDate").Index).Value, #1/1/1900#)
                If IsDate(rawDate) Then
                    effectiveDate = CDate(rawDate)
                ElseIf isError(rawDate) Or VarType(rawDate) = vbString Then
                    Debug.Print "GetEscrowItemsForAccount: escrow item " & _
                                Nz(.Cells(1, tbl.ListColumns("EscrowItemID").Index).Value, "") & _
                                " has an effective date that is not a date; read as blank."
                    effectiveDate = #1/1/1900#
                Else
                    effectiveDate = CDate(rawDate)
                End If
                endDate = .Cells(1, tbl.ListColumns("EndDate").Index).Value

                ' Determine if item should be included
                includeItem = True
                If activeOnly Then includeItem = EscrowItemInEffect(isActive, effectiveDate, endDate, onDate)

                If includeItem Then
                    Set item = CreateObject("Scripting.Dictionary")
                    item("EscrowItemID") = Nz(.Cells(1, tbl.ListColumns("EscrowItemID").Index).Value, "")
                    item("AccountID") = accountID
                    item("Description") = Nz(.Cells(1, tbl.ListColumns("Description").Index).Value, "")
                    item("CategoryID") = Nz(.Cells(1, tbl.ListColumns("CategoryID").Index).Value, "")
                    item("MonthlyAmount") = Nz(.Cells(1, tbl.ListColumns("MonthlyAmount").Index).Value, 0)
                    item("AnnualAmount") = Nz(.Cells(1, tbl.ListColumns("AnnualAmount").Index).Value, 0)
                    item("EffectiveDate") = effectiveDate
                    item("EndDate") = endDate
                    item("IsActive") = isActive
                    item("SortOrder") = Nz(.Cells(1, tbl.ListColumns("SortOrder").Index).Value, 0)

                    ' Calculate effective monthly (sign-preserving:
                    ' a negative amount is a valid refund offset)
                    If item("MonthlyAmount") <> 0 Then
                        item("EffectiveMonthly") = item("MonthlyAmount")
                    ElseIf item("AnnualAmount") <> 0 Then
                        item("EffectiveMonthly") = modFinance.AsMoney(item("AnnualAmount") / 12)
                    Else
                        item("EffectiveMonthly") = 0
                    End If

                    ' Get category name
                    item("CategoryName") = GetCategoryName(item("CategoryID"))

                    result.Add item
                End If
            End If
        End With
    Next i

    ' Sort by SortOrder
    Set GetEscrowItemsForAccount = SortEscrowCollection(result)
End Function

' ============================================================
' WHICH ITEMS APPLY
' ============================================================

Public Function EscrowItemInEffect(ByVal isActive As Boolean, ByVal effectiveDate As Variant, _
                                   ByVal endDate As Variant, ByVal asOf As Date) As Boolean
    ' True when an escrow item applies to a payment due on asOf: it is
    ' active, its effective date (blank: from the start) is on or before
    ' asOf, and its end date (blank: no end) is on or after it.
    EscrowItemInEffect = False
    If Not isActive Then Exit Function
    If IsDate(effectiveDate) Then
        If CDate(effectiveDate) > asOf Then Exit Function
    End If
    If IsDate(endDate) Then
        If CDate(endDate) < asOf Then Exit Function
    End If
    EscrowItemInEffect = True
End Function

Public Function LatestEscrowItems(ByVal accountID As String) As Collection
    ' The escrow items a loan pays from now on, in their order: every active
    ' item with no end date. An item a change of escrow ended is left out;
    ' one that starts at a later date is in. The Loan Wizard's and Account
    ' Manager's escrow lines show these.
    Dim result As Collection, item As Object
    Set result = New Collection
    For Each item In GetEscrowItemsForAccount(accountID, False)
        If modFinance.IsYesOrTrue(item("IsActive")) Then
            If Not IsDate(item("EndDate")) Then result.Add item
        End If
    Next item
    Set LatestEscrowItems = result
End Function

Public Function EscrowTotalOn(items As Collection, ByVal asOf As Date) As Double
    ' The escrow a payment due on asOf pays: the total of the items in a
    ' collection read with activeOnly False that apply on that date.
    Dim item As Object, total As Double
    total = 0
    For Each item In items
        If EscrowItemInEffect(modFinance.IsYesOrTrue(item("IsActive")), item("EffectiveDate"), _
                              item("EndDate"), asOf) Then
            total = total + modFinance.AsMoney(item("EffectiveMonthly"))
        End If
    Next item
    EscrowTotalOn = modFinance.AsMoney(total)
End Function

' ============================================================
' ADD ESCROW ITEM
' ============================================================

Public Function AddEscrowItem(accountID As String, _
                               description As String, _
                               categoryID As String, _
                               monthlyAmount As Double, _
                               Optional annualAmount As Double = 0, _
                               Optional effectiveDate As Variant, _
                               Optional endDate As Variant, _
                               Optional sortOrder As Long = 0, _
                               Optional notes As String = "") As String
    ' Adds a new escrow item and returns the EscrowItemID
    ' Returns empty string if failed
    ' effectiveDate: today when none is given; a date; or "" for none (in
    ' effect from the start).

    Dim ws As Worksheet, tbl As ListObject
    Dim newRow As ListRow
    Dim newID As String

    On Error GoTo ErrorHandler

    AddEscrowItem = ""

    Set ws = ThisWorkbook.Worksheets("data_escrow")
    Set tbl = ws.ListObjects("tbl_EscrowItems")

    If tbl Is Nothing Then
        MsgBox "The escrow items couldn't be loaded. Please try again.", vbExclamation, "Escrow"
        Exit Function
    End If

    newID = GetNextEscrowID()

    Set newRow = tbl.ListRows.Add
    With newRow.Range
        .Cells(1, tbl.ListColumns("EscrowItemID").Index).Value = newID
        .Cells(1, tbl.ListColumns("AccountID").Index).Value = accountID
        .Cells(1, tbl.ListColumns("Description").Index).Value = description
        .Cells(1, tbl.ListColumns("CategoryID").Index).Value = categoryID
        .Cells(1, tbl.ListColumns("MonthlyAmount").Index).Value = modFinance.AsMoney(monthlyAmount)
        .Cells(1, tbl.ListColumns("AnnualAmount").Index).Value = modFinance.AsMoney(annualAmount)
        If IsMissing(effectiveDate) Then
            .Cells(1, tbl.ListColumns("EffectiveDate").Index).Value = Date
        ElseIf IsDate(effectiveDate) Then
            .Cells(1, tbl.ListColumns("EffectiveDate").Index).Value = CDate(effectiveDate)
        Else
            .Cells(1, tbl.ListColumns("EffectiveDate").Index).ClearContents
        End If
        If Not IsMissing(endDate) Then
            If IsDate(endDate) Then .Cells(1, tbl.ListColumns("EndDate").Index).Value = CDate(endDate)
        End If
        .Cells(1, tbl.ListColumns("IsActive").Index).Value = True
        .Cells(1, tbl.ListColumns("SortOrder").Index).Value = sortOrder
    End With

    AddEscrowItem = newID
    Exit Function

ErrorHandler:
    Dim errNum As Long, errDesc As String
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "AddEscrowItem error: " & errNum & " - " & errDesc
    MsgBox "That escrow item couldn't be added because of an unexpected error (" & _
           modFinance.ErrorDetail(errNum, errDesc) & "). Please try again.", vbCritical, "Escrow"
    AddEscrowItem = ""
End Function

' ============================================================
' UPDATE ESCROW ITEM
' ============================================================

Public Function UpdateEscrowItem(escrowItemID As String, _
                                  description As String, _
                                  categoryID As String, _
                                  monthlyAmount As Double, _
                                  Optional annualAmount As Double = 0, _
                                  Optional effectiveDate As Variant, _
                                  Optional endDate As Variant, _
                                  Optional isActive As Boolean = True, _
                                  Optional sortOrder As Long = 0, _
                                  Optional notes As String = "") As Boolean
    ' Updates an existing escrow item
    ' Returns True if successful
    ' effectiveDate and endDate: left as they are when not given; a date;
    ' or "" (or Empty) to empty the cell (from the start / no end).

    Dim ws As Worksheet, tbl As ListObject
    Dim i As Long

    On Error GoTo ErrorHandler

    UpdateEscrowItem = False

    Set ws = ThisWorkbook.Worksheets("data_escrow")
    Set tbl = ws.ListObjects("tbl_EscrowItems")

    If tbl Is Nothing Then Exit Function

    For i = 1 To tbl.ListRows.count
        If Nz(tbl.ListRows(i).Range.Cells(1, tbl.ListColumns("EscrowItemID").Index).Value, "") = escrowItemID Then
            With tbl.ListRows(i).Range
                .Cells(1, tbl.ListColumns("Description").Index).Value = description
                .Cells(1, tbl.ListColumns("CategoryID").Index).Value = categoryID
                .Cells(1, tbl.ListColumns("MonthlyAmount").Index).Value = modFinance.AsMoney(monthlyAmount)
                .Cells(1, tbl.ListColumns("AnnualAmount").Index).Value = modFinance.AsMoney(annualAmount)
                If Not IsMissing(effectiveDate) Then
                    If IsDate(effectiveDate) Then
                        .Cells(1, tbl.ListColumns("EffectiveDate").Index).Value = CDate(effectiveDate)
                    Else
                        .Cells(1, tbl.ListColumns("EffectiveDate").Index).ClearContents
                    End If
                End If
                If Not IsMissing(endDate) Then
                    If IsDate(endDate) Then
                        .Cells(1, tbl.ListColumns("EndDate").Index).Value = CDate(endDate)
                    Else
                        .Cells(1, tbl.ListColumns("EndDate").Index).ClearContents
                    End If
                End If
                .Cells(1, tbl.ListColumns("IsActive").Index).Value = isActive
                .Cells(1, tbl.ListColumns("SortOrder").Index).Value = sortOrder
            End With
            UpdateEscrowItem = True
            Exit Function
        End If
    Next i

    Exit Function

ErrorHandler:
    Dim errNum As Long, errDesc As String
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "UpdateEscrowItem error: " & errNum & " - " & errDesc
    MsgBox "That escrow item couldn't be updated because of an unexpected error (" & _
           modFinance.ErrorDetail(errNum, errDesc) & "). Please try again.", vbCritical, "Escrow"
    UpdateEscrowItem = False
End Function

' ============================================================
' UTILITY FUNCTIONS
' ============================================================


Private Function SortEscrowCollection(col As Collection) As Collection
    ' Sorts collection by SortOrder
    Dim result As Collection
    Dim item As Object
    Dim i As Long, j As Long
    Dim arr() As Variant
    Dim tempItem As Object
    Dim n As Long

    Set result = New Collection

    If col.count = 0 Then
        Set SortEscrowCollection = result
        Exit Function
    End If

    ' Convert to array for sorting
    n = col.count
    ReDim arr(1 To n)

    For i = 1 To n
        Set arr(i) = col(i)
    Next i

    ' Bubble sort by SortOrder
    For i = 1 To n - 1
        For j = i + 1 To n
            If arr(i)("SortOrder") > arr(j)("SortOrder") Then
                Set tempItem = arr(i)
                Set arr(i) = arr(j)
                Set arr(j) = tempItem
            End If
        Next j
    Next i

    ' Build result collection
    For i = 1 To n
        result.Add arr(i)
    Next i

    Set SortEscrowCollection = result
End Function
