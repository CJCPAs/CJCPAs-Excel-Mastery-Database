# Interest Expense Audit VBA

*Educational only, provided "as is." Not professional advice. Back up your file before you run a macro. See the [full disclaimer](../../../README.md#important-disclaimer).*

> **Interest Testing** - VBA starting points for auditing interest expense and accrued interest per GAAS/GAAP (ASC 835)

---

## Account Overview

| Item | Description |
|------|-------------|
| **GL Accounts** | 7700-7799 (interest expense), 2150 (accrued interest) (assumed; set the prefixes in the macro) |
| **Assertions** | Accuracy, Completeness, Cutoff |
| **Risk Level** | Low-Moderate; a useful check for unrecorded debt |
| **Key Standards** | ASC 835-20 (Capitalized Interest), ASC 835-30 (Imputed Interest, Discounts, and Issuance Costs), ASC 470 (Debt) |

**How this differs from the [Debt page](../balance-sheet/debt.md):** that macro estimates interest from the average of the opening and closing balances and compares it with interest *paid*. This one uses the actual payment dates, compares the result with the *GL expense*, and tests the period-end accrual.

---

## Required Inputs

### Input Sheet 1: `GL_Detail`
Interest expense (exported before closing entries) and accrued interest payable. Give accrued interest an opening-balance line dated on or before the first day of the year. If it is dated on the first day, start its description with "Opening" or "Beginning" so the macro can tell it from a reversing entry. See the [standard format](../README.md#gl-detail-format-required-for-all-modules).

### Input Sheets 2 and 3: `Debt_Schedule` and `Interest_Payments`
The same two sheets, with the same columns, as the [Debt page](../balance-sheet/debt.md#required-inputs). Lender labels must be unique and must match between the sheets.

---

## Audit Procedures

Set `yearEnd`, the account prefixes, `DAY_BASIS` (from the note), `TOLERANCE`, and `RATE_GAP` before running.

```vba
Sub AuditInterestExpense()
    '================================================
    ' INTEREST EXPENSE - AUDIT MODULE
    '
    ' INPUTS REQUIRED:
    '   - Sheet "GL_Detail" with interest expense and accrued interest
    '   - Sheet "Debt_Schedule" (same layout as the Debt page)
    '   - Sheet "Interest_Payments" (same layout as the Debt page)
    '
    ' OUTPUTS:
    '   - Creates "Interest_Audit" worksheet
    '   - Recalculates interest loan by loan from dated balances
    '   - Compares the total to the GL
    '   - Estimates accrued interest at period end
    '   - Proves the expense from cash paid and the change in the accrual
    '   - Compares the effective rate to the stated rates
    '
    ' ASSERTIONS TESTED:
    '   - Accuracy (recalculation)
    '   - Completeness (unrecorded interest, or debt missing from the schedule)
    '   - Cutoff (period-end accrual)
    '================================================

    ' PERIOD END - SET THIS for each engagement (default: last completed calendar year-end)
    Dim yearEnd As Date
    yearEnd = DateSerial(Year(Date) - 1, 12, 31)

    ' Placeholders - set for each engagement
    Const EXPENSE_PREFIX As String = "77"     ' Interest expense accounts
    Const ACCRUED_PREFIX As String = "2150"   ' Accrued interest payable accounts
    Const DAY_BASIS As Double = 365           ' 365 or 360: read the note
    Const TOLERANCE As Double = 2500          ' Differences at or below this are passed
    Const RATE_GAP As Double = 0.005          ' Flag an effective rate this far from the stated average

    Dim wsGL As Worksheet
    Dim wsDebt As Worksheet
    Dim wsPay As Worksheet
    Dim wsAudit As Worksheet
    Dim lastRow As Long, lastPay As Long, i As Long, p As Long
    Dim auditRow As Long, firstRow As Long

    On Error Resume Next
    Set wsGL = ThisWorkbook.Sheets("GL_Detail")
    Set wsDebt = ThisWorkbook.Sheets("Debt_Schedule")
    Set wsPay = ThisWorkbook.Sheets("Interest_Payments")
    On Error GoTo 0

    If wsGL Is Nothing Or wsDebt Is Nothing Or wsPay Is Nothing Then
        MsgBox "GL_Detail, Debt_Schedule, and Interest_Payments sheets required.", vbCritical
        Exit Sub
    End If

    ' Excel asks before deleting a prior copy (any notes typed on it are lost). Cancel keeps it and stops the macro.
    On Error Resume Next
    ThisWorkbook.Sheets("Interest_Audit").Delete
    Set wsAudit = ThisWorkbook.Sheets("Interest_Audit")
    On Error GoTo 0
    If Not wsAudit Is Nothing Then Exit Sub

    Set wsAudit = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
    wsAudit.Name = "Interest_Audit"

    Application.ScreenUpdating = False

    Dim yearStart As Date
    yearStart = DateAdd("yyyy", -1, yearEnd + 1)

    wsAudit.Range("A1").Value = "INTEREST EXPENSE - AUDIT WORKPAPER"
    wsAudit.Range("A1").Font.Bold = True
    wsAudit.Range("A1").Font.Size = 14
    wsAudit.Range("A2").Value = "Period: " & Format(yearEnd, "mmmm d, yyyy")
    wsAudit.Range("A3").Value = "Prepared: " & Environ("USERNAME") & " on " & Now
    auditRow = 5

    ' ---- GL amounts ----
    Dim glExpense As Double, openAccrued As Double, closeAccrued As Double
    Dim acct As String, amt As Double

    lastRow = wsGL.Cells(wsGL.Rows.Count, "A").End(xlUp).Row
    For i = 2 To lastRow
        acct = CStr(wsGL.Cells(i, 3).Value)
        amt = NumOrZero(wsGL.Cells(i, 6).Value) - NumOrZero(wsGL.Cells(i, 7).Value)
        If Left(acct, Len(EXPENSE_PREFIX)) = EXPENSE_PREFIX And InAuditYear(wsGL.Cells(i, 1).Value, yearEnd) Then
            glExpense = glExpense + amt
        ElseIf Left(acct, Len(ACCRUED_PREFIX)) = ACCRUED_PREFIX Then
            If OnOrBeforePeriodEnd(wsGL.Cells(i, 1).Value, yearEnd) Then closeAccrued = closeAccrued - amt
            ' Opening accrual: lines dated before the year, undated lines, and first-day lines
            ' described as "Opening ..." or "Beginning ..."
            If OnOrBeforePeriodEnd(wsGL.Cells(i, 1).Value, yearStart - 1) Then
                openAccrued = openAccrued - amt
            ElseIf OnOrBeforePeriodEnd(wsGL.Cells(i, 1).Value, yearStart) And _
                   (LCase(Left(Trim(CStr(wsGL.Cells(i, 5).Value)), 7)) = "opening" Or _
                    LCase(Left(Trim(CStr(wsGL.Cells(i, 5).Value)), 9)) = "beginning") Then
                openAccrued = openAccrued - amt
            End If
        End If
    Next i

    ' ========================================
    ' TEST 1: RECALCULATION BY LOAN
    ' ========================================
    WriteBar wsAudit, auditRow, "TEST 1: RECALCULATION BY LOAN (DATED BALANCES)", 9
    auditRow = auditRow + 1
    WriteHeads wsAudit, auditRow, Array("Lender", "Rate", "Opening", "Principal Paid", "Expected Close", "Per Schedule", "Expected Interest", "Accrued at Period End", "Status")
    auditRow = auditRow + 1
    firstRow = auditRow

    Dim loanName As String, rate As Double, opening As Double, closing As Double
    Dim startDate As Date, lastPaid As Date, payDate As Date
    Dim principalPaid As Double, dollarDays As Double, interestDue As Double, accrual As Double
    Dim totInterest As Double, totAccrual As Double, totDollarDays As Double
    Dim intPaid As Double, matchedPaid As Double

    lastPay = wsPay.Cells(wsPay.Rows.Count, "A").End(xlUp).Row
    lastRow = wsDebt.Cells(wsDebt.Rows.Count, "A").End(xlUp).Row

    For i = 2 To lastRow
        loanName = UCase(Trim(CStr(wsDebt.Cells(i, 1).Value)))
        rate = NumOrZero(wsDebt.Cells(i, 4).Value)
        opening = NumOrZero(wsDebt.Cells(i, 8).Value)
        closing = NumOrZero(wsDebt.Cells(i, 9).Value)
        startDate = yearStart - 1

        ' A loan first drawn this year starts at its original amount on its origination date
        If opening = 0 And IsDate(wsDebt.Cells(i, 5).Value) Then
            If CDate(wsDebt.Cells(i, 5).Value) >= yearStart And CDate(wsDebt.Cells(i, 5).Value) <= yearEnd Then
                opening = NumOrZero(wsDebt.Cells(i, 3).Value)
                startDate = CDate(wsDebt.Cells(i, 5).Value)
            End If
        End If

        ' Dollar-days: opening balance for every day held, less each principal payment for the days after it
        dollarDays = opening * (yearEnd - startDate)
        principalPaid = 0
        lastPaid = startDate
        For p = 2 To lastPay
            If UCase(Trim(CStr(wsPay.Cells(p, 2).Value))) = loanName And IsDate(wsPay.Cells(p, 1).Value) Then
                payDate = CDate(wsPay.Cells(p, 1).Value)
                If payDate >= yearStart And payDate <= yearEnd Then
                    principalPaid = principalPaid + NumOrZero(wsPay.Cells(p, 4).Value)
                    dollarDays = dollarDays - NumOrZero(wsPay.Cells(p, 4).Value) * (yearEnd - payDate)
                    matchedPaid = matchedPaid + NumOrZero(wsPay.Cells(p, 5).Value)
                    If NumOrZero(wsPay.Cells(p, 5).Value) <> 0 And payDate > lastPaid Then lastPaid = payDate
                End If
            End If
        Next p

        interestDue = Round(dollarDays * rate / DAY_BASIS, 2)
        ' Assumes interest was paid through the last payment date
        accrual = Round((opening - principalPaid) * rate / DAY_BASIS * (yearEnd - lastPaid), 2)
        totInterest = totInterest + interestDue
        totAccrual = totAccrual + accrual
        totDollarDays = totDollarDays + dollarDays

        wsAudit.Cells(auditRow, 1).Value = wsDebt.Cells(i, 1).Value
        wsAudit.Cells(auditRow, 2).Value = rate
        wsAudit.Cells(auditRow, 3).Value = opening
        wsAudit.Cells(auditRow, 4).Value = principalPaid
        wsAudit.Cells(auditRow, 5).Value = opening - principalPaid
        wsAudit.Cells(auditRow, 6).Value = closing
        wsAudit.Cells(auditRow, 7).Value = interestDue
        wsAudit.Cells(auditRow, 8).Value = accrual
        WriteFlag wsAudit.Cells(auditRow, 9), Abs(opening - principalPaid - closing) < 1, "BALANCE AGREES", "DRAWS OR PAYMENTS MISSING"
        auditRow = auditRow + 1
    Next i

    wsAudit.Cells(auditRow, 1).Value = "TOTAL"
    wsAudit.Cells(auditRow, 7).Value = totInterest
    wsAudit.Cells(auditRow, 8).Value = totAccrual
    wsAudit.Range(wsAudit.Cells(auditRow, 1), wsAudit.Cells(auditRow, 9)).Font.Bold = True
    wsAudit.Range(wsAudit.Cells(firstRow, 2), wsAudit.Cells(auditRow, 2)).NumberFormat = "0.00%"
    wsAudit.Range(wsAudit.Cells(firstRow, 3), wsAudit.Cells(auditRow, 8)).NumberFormat = "#,##0;(#,##0);-"
    auditRow = auditRow + 1

    For p = 2 To lastPay
        If IsDate(wsPay.Cells(p, 1).Value) Then
            If CDate(wsPay.Cells(p, 1).Value) >= yearStart And CDate(wsPay.Cells(p, 1).Value) <= yearEnd Then
                intPaid = intPaid + NumOrZero(wsPay.Cells(p, 5).Value)
            End If
        End If
    Next p
    If Abs(intPaid - matchedPaid) >= 1 Then
        wsAudit.Cells(auditRow, 1).Value = "Interest paid to lenders not on the schedule (or listed twice): " & Format(intPaid - matchedPaid, "#,##0")
        wsAudit.Cells(auditRow, 1).Interior.Color = RGB(255, 199, 206)
    End If
    auditRow = auditRow + 2

    ' ========================================
    ' TESTS 2-4: COMPARISONS
    ' ========================================
    WriteBar wsAudit, auditRow, "TESTS 2-4: COMPARISON TO THE GL", 9
    auditRow = auditRow + 1
    WriteHeads wsAudit, auditRow, Array("Test", "Expected", "Per GL", "Difference", "Status")
    auditRow = auditRow + 1
    firstRow = auditRow

    wsAudit.Cells(auditRow, 1).Value = "2. Interest expense"
    wsAudit.Cells(auditRow, 2).Value = totInterest
    wsAudit.Cells(auditRow, 3).Value = glExpense
    auditRow = auditRow + 1

    wsAudit.Cells(auditRow, 1).Value = "3. Accrued interest payable"
    wsAudit.Cells(auditRow, 2).Value = totAccrual
    wsAudit.Cells(auditRow, 3).Value = closeAccrued
    auditRow = auditRow + 1

    wsAudit.Cells(auditRow, 1).Value = "4. Paid + closing - opening accrual"
    wsAudit.Cells(auditRow, 2).Value = intPaid + closeAccrued - openAccrued
    wsAudit.Cells(auditRow, 3).Value = glExpense

    For i = firstRow To auditRow
        wsAudit.Cells(i, 4).Value = wsAudit.Cells(i, 3).Value - wsAudit.Cells(i, 2).Value
        WriteFlag wsAudit.Cells(i, 5), Abs(wsAudit.Cells(i, 4).Value) <= TOLERANCE, "WITHIN TOLERANCE", "INVESTIGATE"
    Next i
    wsAudit.Range(wsAudit.Cells(firstRow, 2), wsAudit.Cells(auditRow, 4)).NumberFormat = "#,##0;(#,##0);-"
    auditRow = auditRow + 3

    ' ========================================
    ' TEST 5: EFFECTIVE RATE
    ' ========================================
    WriteBar wsAudit, auditRow, "TEST 5: EFFECTIVE RATE", 9
    auditRow = auditRow + 1
    If totDollarDays > 0 Then
        Dim avgDebt As Double, effRate As Double, statedRate As Double
        avgDebt = totDollarDays / (yearEnd - yearStart + 1)
        effRate = glExpense / totDollarDays * DAY_BASIS
        statedRate = totInterest / totDollarDays * DAY_BASIS
        WriteHeads wsAudit, auditRow, Array("Average Debt", "Effective Rate (GL)", "Stated Rate (weighted)", "Gap", "Status")
        auditRow = auditRow + 1
        wsAudit.Cells(auditRow, 1).Value = Round(avgDebt, 0)
        wsAudit.Cells(auditRow, 1).NumberFormat = "#,##0"
        wsAudit.Cells(auditRow, 2).Value = effRate
        wsAudit.Cells(auditRow, 3).Value = statedRate
        wsAudit.Cells(auditRow, 4).Value = effRate - statedRate
        wsAudit.Range(wsAudit.Cells(auditRow, 2), wsAudit.Cells(auditRow, 4)).NumberFormat = "0.00%"
        If effRate - statedRate > RATE_GAP Then
            WriteFlag wsAudit.Cells(auditRow, 5), False, "", "HIGH - LOOK FOR UNRECORDED DEBT OR FEES"
        Else
            WriteFlag wsAudit.Cells(auditRow, 5), effRate - statedRate >= -RATE_GAP, "REASONABLE", "LOW - LOOK FOR UNRECORDED INTEREST"
        End If
    Else
        wsAudit.Cells(auditRow, 1).Value = "No debt outstanding per the schedule"
    End If
    auditRow = auditRow + 3

    ' ========================================
    ' OPEN MANUAL PROCEDURES
    ' ========================================
    WriteBar wsAudit, auditRow, "MANUAL PROCEDURES STILL OPEN", 9
    auditRow = auditRow + 1
    Dim openItem As Variant
    For Each openItem In Array( _
        "Agree rates, day-count basis, and payment terms to the signed agreements", _
        "Agree balances and interest paid to lender confirmations or statements", _
        "Test amortization of debt issuance costs, discounts, and premiums", _
        "Test capitalized interest, if any, and the cash-paid-for-interest disclosure", _
        "CONCLUSION: [Document conclusion]")
        wsAudit.Cells(auditRow, 1).Value = "[  ] " & openItem
        auditRow = auditRow + 1
    Next openItem

    wsAudit.Columns("A").ColumnWidth = 34
    wsAudit.Columns("B:H").ColumnWidth = 20
    wsAudit.Columns("I").ColumnWidth = 30

    Application.ScreenUpdating = True
    MsgBox "Interest worksheet created. Review the flags and complete the open procedures.", vbInformation

End Sub

' True when a GL line falls on or before a date. Lines with no valid date
' (for example an opening-balance row) are included rather than silently dropped.
Private Function OnOrBeforePeriodEnd(ByVal glDate As Variant, ByVal periodEnd As Date) As Boolean
    If IsDate(glDate) Then
        OnOrBeforePeriodEnd = (CDate(glDate) < periodEnd + 1)
    Else
        OnOrBeforePeriodEnd = True
    End If
End Function

' True when a GL line falls inside the 12 months ending on the period end.
' Lines with no valid date are included rather than silently dropped.
Private Function InAuditYear(ByVal glDate As Variant, ByVal periodEnd As Date) As Boolean
    If IsDate(glDate) Then
        InAuditYear = (CDate(glDate) >= DateAdd("yyyy", -1, periodEnd + 1) And CDate(glDate) < periodEnd + 1)
    Else
        InAuditYear = True
    End If
End Function

' Blank cells and text become zero (an amount stored as text then shows up as a difference)
Private Function NumOrZero(ByVal v As Variant) As Double
    If VarType(v) = vbString Or IsEmpty(v) Or IsError(v) Then Exit Function
    If IsNumeric(v) Then NumOrZero = CDbl(v)
End Function

Private Sub WriteBar(ws As Worksheet, ByVal r As Long, ByVal caption As String, ByVal lastCol As Long)
    ws.Cells(r, 1).Value = caption
    With ws.Range(ws.Cells(r, 1), ws.Cells(r, lastCol))
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(0, 51, 102)
    End With
End Sub

Private Sub WriteHeads(ws As Worksheet, ByVal r As Long, ByVal heads As Variant)
    Dim c As Long
    For c = LBound(heads) To UBound(heads)
        ws.Cells(r, c - LBound(heads) + 1).Value = heads(c)
        ws.Cells(r, c - LBound(heads) + 1).Font.Bold = True
    Next c
End Sub

Private Sub WriteFlag(target As Range, ByVal passed As Boolean, ByVal okText As String, ByVal failText As String)
    If passed Then
        target.Value = okText
        target.Interior.Color = RGB(198, 239, 206)
    Else
        target.Value = failText
        target.Interior.Color = RGB(255, 199, 206)
    End If
End Sub
```

**Limits:** the macro assumes one fixed rate per loan for the year, simple interest between payments, principal reductions on the payment date, and interest paid through the last payment date. Variable-rate loans, interest paid in advance, and revolving lines with draws need a manual recalculation; draws show up as `DRAWS OR PAYMENTS MISSING`.

---

## Test It First: Sample Data and Expected Result

Enter these rows, change the date line to `yearEnd = DateSerial(2025, 12, 31)`, run the macro, and compare your output with the tables below. The data is made up. The year-end accrual contains a planted error.

**`Debt_Schedule`** (headers in row 1)

| Lender | Loan_Type | Original_Amount | Interest_Rate | Origination_Date | Maturity_Date | Monthly_Payment | PY_Balance | CY_Balance | Current_Portion | Collateral | Covenant_Type |
|---|---|---|---|---|---|---|---|---|---|---|---|
| First National Bank | Term loan | 3000000 | 0.065 | 12/31/2019 | 12/31/2029 |  | 1500000 | 1200000 | 300000 | Real estate |  |
| Equipment Finance | Equipment loan | 800000 | 0.085 | 04/01/2025 | 04/15/2030 |  | 0 | 720000 | 160000 | Equipment |  |
| Shareholder note | Note | 300000 | 0.05 | 06/30/2023 | 06/30/2028 |  | 300000 | 300000 | 0 |  |  |

**`Interest_Payments`** (headers in row 1)

| Date | Lender | Payment_Amount | Principal | Interest | Reference |
|---|---|---|---|---|---|
| 03/31/2025 | First National Bank | 99041.1 | 75000 | 24041.1 | ACH |
| 06/30/2025 | First National Bank | 98092.81 | 75000 | 23092.81 | ACH |
| 06/30/2025 | Shareholder note | 15000 | 0 | 15000 | ACH |
| 07/15/2025 | Equipment Finance | 59561.64 | 40000 | 19561.64 | ACH |
| 09/30/2025 | First National Bank | 97117.81 | 75000 | 22117.81 | ACH |
| 10/15/2025 | Equipment Finance | 56282.74 | 40000 | 16282.74 | ACH |
| 12/31/2025 | First National Bank | 95889.04 | 75000 | 20889.04 | ACH |

**`GL_Detail`** (headers in row 1)

| Date | JE_Number | Account | Account_Name | Description | Debit | Credit | Source |
|---|---|---|---|---|---|---|---|
| 01/01/2025 | OB-3 | 2150 | Accrued Interest | Opening balance |  | 7561.64 | GL |
| 01/02/2025 | JE-0102 | 2150 | Accrued Interest | Reverse 2024 accrual | 7561.64 |  | GL |
| 01/02/2025 | JE-0102 | 7700 | Interest Expense | Reverse 2024 accrual |  | 7561.64 | GL |
| 12/31/2025 | JE-PAID | 7700 | Interest Expense | Interest paid in 2025 (sum of payments) | 140985.14 |  | AP |
| 12/31/2025 | JE-1232 | 7700 | Interest Expense | Year-end accrual | 15561.64 |  | GL |
| 12/31/2025 | JE-1232 | 2150 | Accrued Interest | Year-end accrual |  | 15561.64 | GL |

> **Before relying on this output:** a "RECONCILED", "AGREES" or "WITHIN TOLERANCE" flag means only that two inputs agreed. It is not audit evidence that the inputs are right, and it does not replace the manual procedures listed as open. The macro was run on this test data in LibreOffice's VBA-compatible mode, not in Excel; run the same check in your copy of Excel first.

**TEST 1: RECALCULATION BY LOAN**

| Lender | Rate | Opening | Principal Paid | Expected Close | Per Schedule | Expected Interest | Accrued at Period End | Status |
|---|---|---|---|---|---|---|---|---|
| First National Bank | 6.50% | 1,500,000 | 300,000 | 1,200,000 | 1,200,000 | 90,141 | - | BALANCE AGREES |
| Equipment Finance | 8.50% | 800,000 | 80,000 | 720,000 | 720,000 | 48,755 | 12,911 | BALANCE AGREES |
| Shareholder note | 5.00% | 300,000 | - | 300,000 | 300,000 | 15,000 | 7,562 | BALANCE AGREES |
| TOTAL |  |  |  |  |  | 153,896 | 20,472 |  |

Worked by hand for Equipment Finance, drawn April 1, 2025 at 8.5% on a 365-day basis:

| Period | Days | Balance | Interest |
|---|---|---|---|
| 04/01 to 07/15 | 105 | 800,000 | 19,561.64 |
| 07/15 to 10/15 | 92 | 760,000 | 16,282.74 |
| 10/15 to 12/31 (accrued) | 77 | 720,000 | 12,910.68 |
| **Total** | **274** | | **48,755.06** |

**TESTS 2-4: COMPARISON TO THE GL**

| Test | Expected | Per GL | Difference | Status |
|---|---|---|---|---|
| 2. Interest expense | 153,896 | 148,985 | (4,911) | INVESTIGATE |
| 3. Accrued interest payable | 20,472 | 15,562 | (4,911) | INVESTIGATE |
| 4. Paid + closing - opening accrual | 148,985 | 148,985 | - | WITHIN TOLERANCE |

How to read it: Tests 2 and 3 are short by the same $4,911 (negative means the GL is below expected), while Test 4 agrees. So payments were recorded properly and the whole difference is the year-end accrual. The client accrued $8,000 for Equipment Finance instead of $12,910.68. Proposed entry: debit interest expense, credit accrued interest payable, $4,910.68.

**TEST 5: EFFECTIVE RATE**

| Average Debt | Effective Rate (GL) | Stated Rate (weighted) | Gap | Status |
|---|---|---|---|---|
| 2,260,370 | 6.59% | 6.81% | -0.22% | REASONABLE |

---

## Reading an Unusual Effective Rate

| Result | Possible Causes |
|--------|-----------------|
| **GL rate well above stated rates** | Debt missing from the schedule, late fees or penalties, amortization of issuance costs or discount posted to interest, principal posted as interest |
| **GL rate well below stated rates** | Missing accrual, interest posted to principal or to another account, capitalized interest, below-market related-party loans |

Amortization of debt issuance costs is reported as interest expense (ASC 835-30-45-3), so an account that includes it will be above the recalculated coupon interest. Schedule it separately and treat it as a reconciling item.

Notes with no interest, or a rate clearly out of line with the market, may need imputed interest (ASC 835-30-25). Loans between a parent and its subsidiaries, or between subsidiaries of the same parent, are outside that guidance (ASC 835-30-15-3). Disclose the terms of material related-party loans (ASC 850).

---

[⬅️ Back to FS Auditing](../README.md) | [⬅️ Depreciation](./depreciation.md) | [➡️ Income Tax](./income-tax.md)
