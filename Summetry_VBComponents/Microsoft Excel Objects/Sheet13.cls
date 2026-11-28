VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Sheet13"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Option Explicit

Private Sub Worksheet_Activate()
    ' Guard against direct navigation without accountID
    Dim errNum As Long, errDesc As String
    On Error GoTo ActivateError

    Dim accountID As String
    accountID = CStr(modFinance.Nz(Me.Range("LW_AccountID").Value, ""))

    If accountID = "" Then
        modFinance.UnprotectSheet Me
        ' The status line takes the note with severity 0 (informational);
        ' native formatting owns the colors.
        modFinance.WriteStatusLine Me, "LW_StatusMessage", _
            "Open a loan in Account Manager, check its Loan Wizard checkbox ('Setup Loan Payments " & _
            "after Save' or 'Update Remaining Amortization and Payments') and click 'Save'.  " & _
            "The Loan Wizard opens from there.", _
            modFinance.SEV_INFO
        modFinance.ReprotectSheet Me
    End If

    Exit Sub

ActivateError:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "Loan Wizard sheet activate error: " & errNum & " - " & errDesc
    On Error Resume Next
    modFinance.EndBatch True
    Application.EnableEvents = True
    On Error GoTo 0
End Sub

Private Sub Worksheet_Change(ByVal target As Range)
    ' Monitors the questions at the top, the balloon and interest-type
    ' fields, and the fields the count of payments already made reads
    Dim errNum As Long, errDesc As String
    Dim entryDepth As Long, entryEvents As Boolean

    On Error GoTo ChangeFail
    entryDepth = modFinance.BatchDepth()
    entryEvents = Application.EnableEvents
    If target.CountLarge > 1 Then Exit Sub

    ' Revert spacer-row category selections (escrow grid + interest category).
    ' A failure is passed on to the handler below, which reports it.
    modFinance.RevertCategorySpacerSelection Me, target

    ' ---- The questions at the top: "Have you made any payments on this
    ' loan yet?" or "What Changed?", and "Calculations will be based
    ' upon:" ----
    Dim calcModeRng As Range
    On Error Resume Next
    Set calcModeRng = Union(Me.Range("LW_PaymentsYet"), Me.Range("LW_WhatChanged"), _
                            Me.Range("LW_BasedUpon"))
    On Error GoTo ChangeFail

    If Not calcModeRng Is Nothing Then
        If Not Intersect(target, calcModeRng) Is Nothing Then
            Application.EnableEvents = False
            modLoanWizard.LW_OnCalcModeChange
            Application.EnableEvents = True
        End If
    End If

     ' ---- Balloon checkbox or Balloon Payment Structure changed ----
     Dim balloonRng As Range
     On Error Resume Next
     Set balloonRng = Union(Me.Range("LW_HasBalloon"), Me.Range("LW_BalloonStructure"))
     On Error GoTo ChangeFail
     If Not balloonRng Is Nothing Then
         If Not Intersect(target, balloonRng) Is Nothing Then
             Application.EnableEvents = False
             modLoanWizard.LW_OnBalloonToggle
             Application.EnableEvents = True
         End If
     End If

     ' ---- The first date field changed: for a change of rate, payment or
     ' escrow the balance and the payments left follow it; otherwise the
     ' payments already made are counted again ----
     Dim startRng As Range
     On Error Resume Next
     Set startRng = Me.Range("LW_StartDate")
     On Error GoTo ChangeFail
     If Not startRng Is Nothing Then
         If Not Intersect(target, startRng) Is Nothing Then
             Application.EnableEvents = False
             modLoanWizard.LW_OnStartDateChange
             Application.EnableEvents = True
         End If
     End If

     ' ---- The Next Payment Due Date, the number of payments, the
     ' frequency or Pay Bill From changed: the payments already made are
     ' counted again, and the completed-payment choices name the paying
     ' account ----
     Dim countRng As Range
     On Error Resume Next
     Set countRng = Union(Me.Range("LW_NextDueDate"), Me.Range("LW_TermPayments"), _
                          Me.Range("LW_PaymentFreq"), Me.Range("LW_PayFrom"))
     On Error GoTo ChangeFail
     If Not countRng Is Nothing Then
         If Not Intersect(target, countRng) Is Nothing Then
             Application.EnableEvents = False
             modLoanWizard.LW_RefreshCompleted
             Application.EnableEvents = True
         End If
     End If

     ' ---- InterestType changed ----
     Dim intTypeRng As Range
     On Error Resume Next
     Set intTypeRng = Me.Range("LW_InterestType")
     On Error GoTo ChangeFail
     If Not intTypeRng Is Nothing Then
         If Not Intersect(target, intTypeRng) Is Nothing Then
             Application.EnableEvents = False
             modLoanWizard.LW_ApplyInterestTypeState
             Application.EnableEvents = True
         End If
     End If
    Exit Sub

ChangeFail:
    errNum = Err.Number
    errDesc = Err.description
    modFinance.RecoverFromError "Loan Wizard change", errNum, errDesc, entryDepth, entryEvents, Me
End Sub

