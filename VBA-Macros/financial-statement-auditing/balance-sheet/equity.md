# Stockholders' Equity Audit VBA

*Educational only, provided "as is." Not professional advice. Back up your file before you run a macro. See the [full disclaimer](../../../README.md#important-disclaimer).*

> **Equity Testing** - VBA starting points for auditing stockholders' equity per GAAS/GAAP

---

## Account Overview

| Item | Description |
|------|-------------|
| **GL Accounts** | 3000-3999 (typically) |
| **Assertions** | Existence, Completeness, Valuation, Rights, Presentation |
| **Risk Level** | Low-Moderate (complex transactions) |
| **Key Standards** | ASC 505 (Equity), ASC 718 (Stock Compensation) |

---

## Required Inputs

### Input Sheet 1: `GL_Detail`
General ledger detail for equity accounts

`GL_Detail` needs an opening-balance line per account (or all activity since inception) for balances to tie.

Export before closing entries, or after them, but be consistent: retained earnings per GL excludes current-year net income until the books are closed.

### Input Sheet 2: `Equity_Schedule`
Equity rollforward schedule

| Column | Header | Example |
|--------|--------|---------|
| A | `Account` | 3100 |
| B | `Description` | Common Stock |
| C | `PY_Balance` | 100000 |
| D | `Issuances` | 25000 |
| E | `Repurchases` | 0 |
| F | `Dividends` | 0 |
| G | `Net_Income` | 0 |
| H | `Other` | 0 |
| I | `CY_Balance` | 125000 |

Enter repurchases and dividends as **positive** numbers (the macro subtracts them) and contra-equity balances such as treasury stock as negatives.

### Input Sheet 3: `Stock_Transactions`
Detail of stock transactions during the year

| Column | Header | Example |
|--------|--------|---------|
| A | `Date` | 03/15/2024 |
| B | `Type` | Issuance |
| C | `Shares` | 15000 |
| D | `Par_Value` | 1 |
| E | `Issue_Price` | 15 |
| F | `Total_Proceeds` | 225000 |
| G | `Common_Stock` | 15000 |
| H | `APIC` | 210000 |
| I | `Board_Approval` | 03/01/2024 |

---

## Audit Procedures

```vba
Sub AuditEquity()
    '================================================
    ' STOCKHOLDERS' EQUITY - COMPLETE AUDIT MODULE
    '
    ' INPUTS REQUIRED:
    '   - Sheet "GL_Detail" with equity transactions
    '   - Sheet "Equity_Schedule" with rollforward
    '   - Sheet "Stock_Transactions" with transaction detail
    '
    ' OUTPUTS:
    '   - Creates "Equity_Audit" worksheet
    '   - Reconciles schedule to GL
    '   - Tests equity rollforward
    '   - Verifies stock transaction accounting
    '
    ' ASSERTIONS TESTED:
    '   - Existence (equity accounts exist)
    '   - Completeness (all transactions recorded)
    '   - Valuation (amounts accurate)
    '   - Rights (proper authorization)
    '================================================

    ' PERIOD END - SET THIS for each engagement (default: last completed calendar year-end)
    Dim yearEnd As Date
    yearEnd = DateSerial(Year(Date) - 1, 12, 31)

    Dim wsGL As Worksheet
    Dim wsEquity As Worksheet
    Dim wsTrans As Worksheet
    Dim wsAudit As Worksheet
    Dim lastRow As Long, i As Long
    Dim auditRow As Long

    On Error Resume Next
    Set wsGL = ThisWorkbook.Sheets("GL_Detail")
    Set wsEquity = ThisWorkbook.Sheets("Equity_Schedule")
    Set wsTrans = ThisWorkbook.Sheets("Stock_Transactions")
    On Error GoTo 0

    If wsGL Is Nothing Or wsEquity Is Nothing Then
        MsgBox "GL_Detail and Equity_Schedule sheets required.", vbCritical
        Exit Sub
    End If

    ' Create audit worksheet
    ' Excel asks before deleting a prior copy (any notes typed on it are lost). Cancel keeps it and stops the macro.
    On Error Resume Next
    ThisWorkbook.Sheets("Equity_Audit").Delete
    Set wsAudit = ThisWorkbook.Sheets("Equity_Audit")
    On Error GoTo 0
    If Not wsAudit Is Nothing Then Exit Sub

    Set wsAudit = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
    wsAudit.Name = "Equity_Audit"

    Application.ScreenUpdating = False

    With wsAudit
        .Range("A1").Value = "STOCKHOLDERS' EQUITY - AUDIT WORKPAPER"
        .Range("A1").Font.Bold = True
        .Range("A1").Font.Size = 14

        .Range("A2").Value = "Period: " & Format(yearEnd, "mmmm d, yyyy")
        .Range("A3").Value = "Prepared: " & Environ("USERNAME") & " on " & Now

        auditRow = 5

        ' ========================================
        ' TEST 1: EQUITY SCHEDULE TO GL RECONCILIATION
        ' ========================================
        .Cells(auditRow, 1).Value = "TEST 1: EQUITY SCHEDULE TO GL RECONCILIATION"
        .Cells(auditRow, 1).Font.Bold = True
        .Cells(auditRow, 1).Interior.Color = RGB(0, 51, 102)
        .Cells(auditRow, 1).Font.Color = RGB(255, 255, 255)
        .Range(.Cells(auditRow, 1), .Cells(auditRow, 6)).Merge
        auditRow = auditRow + 2

        ' Build dictionary of GL balances by account
        Dim glDict As Object
        Set glDict = CreateObject("Scripting.Dictionary")

        lastRow = wsGL.Cells(wsGL.Rows.Count, "A").End(xlUp).Row
        For i = 2 To lastRow
            Dim acctNum As String
            Dim acctBal As Double

            acctNum = CStr(wsGL.Cells(i, 3).Value)

            ' Equity accounts (3xxx) - credit balance
            If Left(acctNum, 1) = "3" And OnOrBeforePeriodEnd(wsGL.Cells(i, 1).Value, yearEnd) Then
                acctBal = wsGL.Cells(i, 7).Value - wsGL.Cells(i, 6).Value

                If glDict.Exists(acctNum) Then
                    glDict(acctNum) = glDict(acctNum) + acctBal
                Else
                    glDict.Add acctNum, acctBal
                End If
            End If
        Next i

        .Cells(auditRow, 1).Value = "Account"
        .Cells(auditRow, 2).Value = "Description"
        .Cells(auditRow, 3).Value = "GL Balance"
        .Cells(auditRow, 4).Value = "Schedule"
        .Cells(auditRow, 5).Value = "Difference"
        .Cells(auditRow, 6).Value = "Status"
        .Range(.Cells(auditRow, 1), .Cells(auditRow, 6)).Font.Bold = True
        auditRow = auditRow + 1

        Dim reconStart As Long
        reconStart = auditRow

        Dim totalGLEquity As Double, totalSLEquity As Double

        lastRow = wsEquity.Cells(wsEquity.Rows.Count, "A").End(xlUp).Row
        For i = 2 To lastRow
            Dim eqAcct As String
            Dim eqDesc As String
            Dim eqBal As Double
            Dim glBal As Double

            eqAcct = CStr(wsEquity.Cells(i, 1).Value)
            eqDesc = wsEquity.Cells(i, 2).Value
            eqBal = wsEquity.Cells(i, 9).Value

            glBal = 0
            If glDict.Exists(eqAcct) Then
                glBal = glDict(eqAcct)
                glDict.Remove eqAcct  ' What is left over is not on the schedule
            End If

            .Cells(auditRow, 1).Value = eqAcct
            .Cells(auditRow, 2).Value = eqDesc
            .Cells(auditRow, 3).Value = glBal
            .Cells(auditRow, 4).Value = eqBal
            .Cells(auditRow, 5).Value = glBal - eqBal

            If Abs(glBal - eqBal) < 1 Then
                .Cells(auditRow, 6).Value = "RECONCILED"
                .Cells(auditRow, 6).Interior.Color = RGB(198, 239, 206)
            Else
                .Cells(auditRow, 6).Value = "DIFFERENCE"
                .Cells(auditRow, 6).Interior.Color = RGB(255, 199, 206)
            End If

            totalGLEquity = totalGLEquity + glBal
            totalSLEquity = totalSLEquity + eqBal
            auditRow = auditRow + 1
        Next i

        ' Equity accounts in the GL that the schedule omits
        Dim missKey As Variant
        For Each missKey In glDict.Keys
            If Abs(glDict(missKey)) >= 1 Then
                .Cells(auditRow, 1).Value = missKey
                .Cells(auditRow, 3).Value = glDict(missKey)
                .Cells(auditRow, 4).Value = 0
                .Cells(auditRow, 5).Value = glDict(missKey)
                .Cells(auditRow, 6).Value = "NOT ON SCHEDULE"
                .Cells(auditRow, 6).Interior.Color = RGB(255, 199, 206)
                totalGLEquity = totalGLEquity + glDict(missKey)
                auditRow = auditRow + 1
            End If
        Next missKey

        ' Total
        .Cells(auditRow, 1).Value = "TOTAL EQUITY"
        .Cells(auditRow, 1).Font.Bold = True
        .Cells(auditRow, 3).Value = totalGLEquity
        .Cells(auditRow, 3).Font.Bold = True
        .Cells(auditRow, 4).Value = totalSLEquity
        .Cells(auditRow, 4).Font.Bold = True
        .Cells(auditRow, 5).Value = totalGLEquity - totalSLEquity
        auditRow = auditRow + 1

        .Range(.Cells(reconStart, 3), .Cells(auditRow - 1, 5)).NumberFormat = "_($* #,##0_);_($* (#,##0);_($* ""-""??_);_(@_)"

        auditRow = auditRow + 2

        ' ========================================
        ' TEST 2: EQUITY ROLLFORWARD
        ' ========================================
        .Cells(auditRow, 1).Value = "TEST 2: EQUITY ROLLFORWARD"
        .Cells(auditRow, 1).Font.Bold = True
        .Cells(auditRow, 1).Interior.Color = RGB(0, 51, 102)
        .Cells(auditRow, 1).Font.Color = RGB(255, 255, 255)
        .Range(.Cells(auditRow, 1), .Cells(auditRow, 9)).Merge
        auditRow = auditRow + 2

        .Cells(auditRow, 1).Value = "Account"
        .Cells(auditRow, 2).Value = "PY Bal"
        .Cells(auditRow, 3).Value = "Issuances"
        .Cells(auditRow, 4).Value = "Repurchases"
        .Cells(auditRow, 5).Value = "Dividends"
        .Cells(auditRow, 6).Value = "Net Inc"
        .Cells(auditRow, 7).Value = "Other"
        .Cells(auditRow, 8).Value = "Expected"
        .Cells(auditRow, 9).Value = "CY Bal"
        .Range(.Cells(auditRow, 1), .Cells(auditRow, 9)).Font.Bold = True
        auditRow = auditRow + 1

        Dim rollStart As Long
        rollStart = auditRow

        lastRow = wsEquity.Cells(wsEquity.Rows.Count, "A").End(xlUp).Row
        For i = 2 To lastRow
            Dim pyBal As Double
            Dim issues As Double
            Dim repurch As Double
            Dim divs As Double
            Dim netInc As Double
            Dim other As Double
            Dim cyBal As Double
            Dim expected As Double

            pyBal = wsEquity.Cells(i, 3).Value
            issues = wsEquity.Cells(i, 4).Value
            repurch = wsEquity.Cells(i, 5).Value
            divs = wsEquity.Cells(i, 6).Value
            netInc = wsEquity.Cells(i, 7).Value
            other = wsEquity.Cells(i, 8).Value
            cyBal = wsEquity.Cells(i, 9).Value

            expected = pyBal + issues - repurch - divs + netInc + other

            .Cells(auditRow, 1).Value = wsEquity.Cells(i, 2).Value
            .Cells(auditRow, 2).Value = pyBal
            .Cells(auditRow, 3).Value = issues
            .Cells(auditRow, 4).Value = repurch
            .Cells(auditRow, 5).Value = divs
            .Cells(auditRow, 6).Value = netInc
            .Cells(auditRow, 7).Value = other
            .Cells(auditRow, 8).Value = expected
            .Cells(auditRow, 9).Value = cyBal

            ' Color code if expected doesn't match actual
            If Abs(expected - cyBal) > 1 Then
                .Cells(auditRow, 8).Interior.Color = RGB(255, 199, 206)
                .Cells(auditRow, 9).Interior.Color = RGB(255, 199, 206)
            End If

            auditRow = auditRow + 1
        Next i

        .Range(.Cells(rollStart, 2), .Cells(auditRow - 1, 9)).NumberFormat = "_($* #,##0_);_($* (#,##0);_($* ""-""??_);_(@_)"

        auditRow = auditRow + 2

        ' ========================================
        ' TEST 3: STOCK TRANSACTION TESTING
        ' ========================================
        If Not wsTrans Is Nothing Then
            .Cells(auditRow, 1).Value = "TEST 3: STOCK TRANSACTION TESTING"
            .Cells(auditRow, 1).Font.Bold = True
            .Cells(auditRow, 1).Interior.Color = RGB(0, 51, 102)
            .Cells(auditRow, 1).Font.Color = RGB(255, 255, 255)
            .Range(.Cells(auditRow, 1), .Cells(auditRow, 9)).Merge
            auditRow = auditRow + 2

            .Cells(auditRow, 1).Value = "Date"
            .Cells(auditRow, 2).Value = "Type"
            .Cells(auditRow, 3).Value = "Shares"
            .Cells(auditRow, 4).Value = "Price"
            .Cells(auditRow, 5).Value = "Total"
            .Cells(auditRow, 6).Value = "C/S"
            .Cells(auditRow, 7).Value = "APIC"
            .Cells(auditRow, 8).Value = "Calc Check"
            .Cells(auditRow, 9).Value = "Auth?"
            .Range(.Cells(auditRow, 1), .Cells(auditRow, 9)).Font.Bold = True
            auditRow = auditRow + 1

            Dim transStart As Long
            transStart = auditRow

            lastRow = wsTrans.Cells(wsTrans.Rows.Count, "A").End(xlUp).Row
            For i = 2 To lastRow
                Dim trShares As Double
                Dim trPar As Double
                Dim trPrice As Double
                Dim trTotal As Double
                Dim trCS As Double
                Dim trAPIC As Double
                Dim calcCS As Double
                Dim calcAPIC As Double

                trShares = wsTrans.Cells(i, 3).Value
                trPar = wsTrans.Cells(i, 4).Value
                trPrice = wsTrans.Cells(i, 5).Value
                trTotal = wsTrans.Cells(i, 6).Value
                trCS = Val(wsTrans.Cells(i, 7).Value)  ' Val: "N/A" on repurchases becomes 0
                trAPIC = Val(wsTrans.Cells(i, 8).Value)

                calcCS = trShares * trPar
                calcAPIC = trTotal - calcCS

                .Cells(auditRow, 1).Value = wsTrans.Cells(i, 1).Value
                .Cells(auditRow, 2).Value = wsTrans.Cells(i, 2).Value
                .Cells(auditRow, 3).Value = trShares
                .Cells(auditRow, 4).Value = trPrice
                .Cells(auditRow, 5).Value = trTotal
                .Cells(auditRow, 6).Value = trCS
                .Cells(auditRow, 7).Value = trAPIC

                ' Verify calculation
                Dim calcOK As Boolean
                calcOK = (Abs(trShares * trPrice - trTotal) < 1)  ' Shares x price = total
                If InStr(1, wsTrans.Cells(i, 2).Value, "repurchase", vbTextCompare) = 0 Then
                    ' Issuances: par to common stock, excess to APIC
                    calcOK = calcOK And Abs(trCS - calcCS) < 1 And Abs(trAPIC - calcAPIC) < 1
                End If

                If calcOK Then
                    .Cells(auditRow, 8).Value = "VERIFIED"
                    .Cells(auditRow, 8).Interior.Color = RGB(198, 239, 206)
                Else
                    .Cells(auditRow, 8).Value = "ERROR"
                    .Cells(auditRow, 8).Interior.Color = RGB(255, 199, 206)
                End If

                ' Check board approval is dated on or before the transaction
                Dim authOK As Boolean
                authOK = False
                If IsDate(wsTrans.Cells(i, 9).Value) And IsDate(wsTrans.Cells(i, 1).Value) Then
                    authOK = (CDate(wsTrans.Cells(i, 9).Value) <= CDate(wsTrans.Cells(i, 1).Value))
                End If
                If authOK Then
                    .Cells(auditRow, 9).Value = "YES"
                    .Cells(auditRow, 9).Interior.Color = RGB(198, 239, 206)
                Else
                    .Cells(auditRow, 9).Value = "NO/LATE"
                    .Cells(auditRow, 9).Interior.Color = RGB(255, 199, 206)
                End If

                auditRow = auditRow + 1
            Next i

            .Range(.Cells(transStart, 3), .Cells(auditRow - 1, 3)).NumberFormat = "#,##0"
            .Range(.Cells(transStart, 4), .Cells(auditRow - 1, 4)).NumberFormat = "$#,##0.00"
            .Range(.Cells(transStart, 5), .Cells(auditRow - 1, 7)).NumberFormat = "_($* #,##0_);_($* (#,##0);_($* ""-""??_);_(@_)"

            auditRow = auditRow + 2
        End If

        ' ========================================
        ' TEST 4: RETAINED EARNINGS RECONCILIATION
        ' ========================================
        .Cells(auditRow, 1).Value = "TEST 4: RETAINED EARNINGS RECONCILIATION"
        .Cells(auditRow, 1).Font.Bold = True
        .Cells(auditRow, 1).Interior.Color = RGB(0, 51, 102)
        .Cells(auditRow, 1).Font.Color = RGB(255, 255, 255)
        .Range(.Cells(auditRow, 1), .Cells(auditRow, 4)).Merge
        auditRow = auditRow + 2

        .Cells(auditRow, 1).Value = "Beginning Retained Earnings"
        .Cells(auditRow, 2).Value = "[Enter from PY financials]"
        .Cells(auditRow, 2).Interior.Color = RGB(255, 255, 204)
        auditRow = auditRow + 1

        .Cells(auditRow, 1).Value = "Add: Net Income"
        .Cells(auditRow, 2).Value = "[Enter from IS]"
        .Cells(auditRow, 2).Interior.Color = RGB(255, 255, 204)
        auditRow = auditRow + 1

        .Cells(auditRow, 1).Value = "Less: Dividends Declared"
        .Cells(auditRow, 2).Value = "[Enter]"
        .Cells(auditRow, 2).Interior.Color = RGB(255, 255, 204)
        auditRow = auditRow + 1

        .Cells(auditRow, 1).Value = "Less: Treasury Stock Charges to RE"  ' Only retirement/reissuance losses; the treasury balance itself is separate
        .Cells(auditRow, 2).Value = "[Enter]"
        .Cells(auditRow, 2).Interior.Color = RGB(255, 255, 204)
        auditRow = auditRow + 1

        .Cells(auditRow, 1).Value = "Other Adjustments"
        .Cells(auditRow, 2).Value = "[Enter]"
        .Cells(auditRow, 2).Interior.Color = RGB(255, 255, 204)
        auditRow = auditRow + 1

        .Cells(auditRow, 1).Value = "Calculated Ending RE"
        .Cells(auditRow, 1).Font.Bold = True
        .Cells(auditRow, 2).Formula = "=N(B" & auditRow - 5 & ")+N(B" & auditRow - 4 & ")-N(B" & auditRow - 3 & ")-N(B" & auditRow - 2 & ")+N(B" & auditRow - 1 & ")"
        auditRow = auditRow + 1

        .Cells(auditRow, 1).Value = "Per GL"
        .Cells(auditRow, 2).Value = "[Enter]"
        .Cells(auditRow, 2).Interior.Color = RGB(255, 255, 204)
        auditRow = auditRow + 1

        .Cells(auditRow, 1).Value = "Difference"
        .Cells(auditRow, 1).Font.Bold = True
        .Cells(auditRow, 2).Formula = "=N(B" & auditRow - 2 & ")-N(B" & auditRow - 1 & ")"
        auditRow = auditRow + 1

        auditRow = auditRow + 2

        ' ========================================
        ' AUDIT SUMMARY
        ' ========================================
        .Cells(auditRow, 1).Value = "AUDIT SUMMARY"
        .Cells(auditRow, 1).Font.Bold = True
        .Cells(auditRow, 1).Interior.Color = RGB(0, 51, 102)
        .Cells(auditRow, 1).Font.Color = RGB(255, 255, 255)
        .Range(.Cells(auditRow, 1), .Cells(auditRow, 4)).Merge
        auditRow = auditRow + 2

        .Cells(auditRow, 1).Value = "Total Stockholders' Equity:"
        .Cells(auditRow, 2).Value = totalSLEquity
        .Cells(auditRow, 2).NumberFormat = "_($* #,##0_);_($* (#,##0);_($* ""-""??_);_(@_)"
        auditRow = auditRow + 2

        .Cells(auditRow, 1).Value = "Procedures Performed:"
        auditRow = auditRow + 1

        .Cells(auditRow, 1).Value = "  " & ChrW(10003) & " Schedule to GL reconciliation"
        auditRow = auditRow + 1
        .Cells(auditRow, 1).Value = "  " & ChrW(10003) & " Equity rollforward testing"
        auditRow = auditRow + 1
        .Cells(auditRow, 1).Value = "  " & IIf(wsTrans Is Nothing, ChrW(9744), ChrW(10003)) & " Stock transaction testing"
        auditRow = auditRow + 1
        .Cells(auditRow, 1).Value = "  " & ChrW(9744) & " Board minutes review (manual)"
        auditRow = auditRow + 1
        .Cells(auditRow, 1).Value = "  " & ChrW(9744) & " Stock certificate inspection (manual)"
        auditRow = auditRow + 1
        .Cells(auditRow, 1).Value = "  " & ChrW(9744) & " Transfer agent confirmation (manual)"
        auditRow = auditRow + 2

        .Cells(auditRow, 1).Value = "CONCLUSION:"
        .Cells(auditRow, 1).Font.Bold = True
        auditRow = auditRow + 1
        .Cells(auditRow, 1).Value = "[Document conclusion]"
        .Cells(auditRow, 1).Font.Italic = True

        .Columns("A").ColumnWidth = 30
        .Columns("B:I").ColumnWidth = 14

    End With

    Application.ScreenUpdating = True

    MsgBox "Equity Audit Complete!" & vbCrLf & _
           "Total Equity: " & Format(totalSLEquity, "$#,##0"), vbInformation

End Sub

' Helper: True when a GL line falls on or before period end. Lines with no valid date
' (for example an opening-balance row) are included rather than silently dropped.
Private Function OnOrBeforePeriodEnd(ByVal glDate As Variant, ByVal periodEnd As Date) As Boolean
    If IsDate(glDate) Then
        OnOrBeforePeriodEnd = (CDate(glDate) < periodEnd + 1)
    Else
        OnOrBeforePeriodEnd = True
    End If
End Function
```

---

## Dividend Testing

```vba
Sub TestDividends()
    '================================================
    ' DIVIDEND TESTING
    '
    ' Tests dividend declarations and payments for:
    '   - Proper authorization
    '   - Correct calculation
    '   - Proper recording
    '================================================

    ' PERIOD END - SET THIS for each engagement (default: last completed calendar year-end)
    Dim yearEnd As Date
    yearEnd = DateSerial(Year(Date) - 1, 12, 31)

    Dim wsAudit As Worksheet
    Dim auditRow As Long

    ' Excel asks before deleting a prior copy (any notes typed on it are lost). Cancel keeps it and stops the macro.
    On Error Resume Next
    ThisWorkbook.Sheets("Dividend_Testing").Delete
    Set wsAudit = ThisWorkbook.Sheets("Dividend_Testing")
    On Error GoTo 0
    If Not wsAudit Is Nothing Then Exit Sub

    Set wsAudit = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
    wsAudit.Name = "Dividend_Testing"

    With wsAudit
        .Range("A1").Value = "DIVIDEND TESTING WORKPAPER"
        .Range("A1").Font.Bold = True
        .Range("A1").Font.Size = 14
        .Range("A2").Value = "Period: " & Format(yearEnd, "mmmm d, yyyy")

        auditRow = 4

        ' Dividend declarations
        .Cells(auditRow, 1).Value = "DIVIDEND DECLARATIONS"
        .Cells(auditRow, 1).Font.Bold = True
        .Cells(auditRow, 1).Interior.Color = RGB(0, 51, 102)
        .Cells(auditRow, 1).Font.Color = RGB(255, 255, 255)
        .Range(.Cells(auditRow, 1), .Cells(auditRow, 8)).Merge
        auditRow = auditRow + 2

        .Cells(auditRow, 1).Value = "Declaration Date"
        .Cells(auditRow, 2).Value = "Record Date"
        .Cells(auditRow, 3).Value = "Payment Date"
        .Cells(auditRow, 4).Value = "Type"
        .Cells(auditRow, 5).Value = "Per Share"
        .Cells(auditRow, 6).Value = "Shares O/S"
        .Cells(auditRow, 7).Value = "Total Div"
        .Cells(auditRow, 8).Value = "Board Auth"
        .Range(.Cells(auditRow, 1), .Cells(auditRow, 8)).Font.Bold = True
        auditRow = auditRow + 1

        ' Sample rows for input
        Dim r As Long
        For r = 1 To 4
            .Cells(auditRow, 1).Interior.Color = RGB(255, 255, 204)
            .Cells(auditRow, 2).Interior.Color = RGB(255, 255, 204)
            .Cells(auditRow, 3).Interior.Color = RGB(255, 255, 204)
            .Cells(auditRow, 4).Interior.Color = RGB(255, 255, 204)
            .Cells(auditRow, 5).Interior.Color = RGB(255, 255, 204)
            .Cells(auditRow, 6).Interior.Color = RGB(255, 255, 204)
            .Cells(auditRow, 7).Formula = "=E" & auditRow & "*F" & auditRow
            .Cells(auditRow, 8).Interior.Color = RGB(255, 255, 204)
            auditRow = auditRow + 1
        Next r

        auditRow = auditRow + 2

        ' Testing checklist
        .Cells(auditRow, 1).Value = "DIVIDEND TESTING CHECKLIST"
        .Cells(auditRow, 1).Font.Bold = True
        auditRow = auditRow + 2

        Dim checks As Variant
        checks = Array( _
            "Board approved dividend declaration (review minutes)", _
            "Dividend per share agrees to board resolution", _
            "Record date and payment date agree to resolution", _
            "Shares outstanding at record date verified", _
            "Total dividend calculation verified", _
            "Dividend payable recorded at declaration date", _
            "Cash payment recorded at payment date", _
            "Retained earnings properly reduced", _
            "No dividends in violation of debt covenants", _
            "Dividend permitted under state law (surplus/solvency tests) and charter")

        Dim chk As Variant
        For Each chk In checks
            .Cells(auditRow, 1).Value = ChrW(9744) & " " & chk
            .Cells(auditRow, 3).Value = "[Y/N/NA]"
            .Cells(auditRow, 3).Interior.Color = RGB(255, 255, 204)
            auditRow = auditRow + 1
        Next chk

        .Columns("A").ColumnWidth = 50
        .Columns("B:H").ColumnWidth = 14

    End With

    MsgBox "Dividend Testing Template Created!", vbInformation

End Sub
```

---

## Stock Compensation (ASC 718)

```vba
Sub TestStockCompensation()
    '================================================
    ' STOCK COMPENSATION TESTING (ASC 718)
    '
    ' For companies with stock options or restricted stock
    '================================================

    ' PERIOD END - SET THIS for each engagement (default: last completed calendar year-end)
    Dim yearEnd As Date
    yearEnd = DateSerial(Year(Date) - 1, 12, 31)

    Dim wsAudit As Worksheet
    Dim auditRow As Long

    ' Excel asks before deleting a prior copy (any notes typed on it are lost). Cancel keeps it and stops the macro.
    On Error Resume Next
    ThisWorkbook.Sheets("StockComp_Testing").Delete
    Set wsAudit = ThisWorkbook.Sheets("StockComp_Testing")
    On Error GoTo 0
    If Not wsAudit Is Nothing Then Exit Sub

    Set wsAudit = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
    wsAudit.Name = "StockComp_Testing"

    With wsAudit
        .Range("A1").Value = "STOCK COMPENSATION TESTING (ASC 718)"
        .Range("A1").Font.Bold = True
        .Range("A1").Font.Size = 14
        .Range("A2").Value = "Period: " & Format(yearEnd, "mmmm d, yyyy")

        auditRow = 4

        ' Stock option grants
        .Cells(auditRow, 1).Value = "STOCK OPTION GRANTS"
        .Cells(auditRow, 1).Font.Bold = True
        .Cells(auditRow, 1).Interior.Color = RGB(0, 51, 102)
        .Cells(auditRow, 1).Font.Color = RGB(255, 255, 255)
        .Range(.Cells(auditRow, 1), .Cells(auditRow, 9)).Merge
        auditRow = auditRow + 2

        .Cells(auditRow, 1).Value = "Grant Date"
        .Cells(auditRow, 2).Value = "Grantee"
        .Cells(auditRow, 3).Value = "Options"
        .Cells(auditRow, 4).Value = "Strike"
        .Cells(auditRow, 5).Value = "FV/Option"
        .Cells(auditRow, 6).Value = "Total FV"
        .Cells(auditRow, 7).Value = "Vesting"
        .Cells(auditRow, 8).Value = "CY Expense"
        .Cells(auditRow, 9).Value = "Status"
        .Range(.Cells(auditRow, 1), .Cells(auditRow, 9)).Font.Bold = True
        auditRow = auditRow + 1

        ' Sample rows
        Dim r As Long
        For r = 1 To 5
            .Range(.Cells(auditRow, 1), .Cells(auditRow, 8)).Interior.Color = RGB(255, 255, 204)
            auditRow = auditRow + 1
        Next r

        auditRow = auditRow + 2

        ' Valuation inputs
        .Cells(auditRow, 1).Value = "OPTION VALUATION INPUTS (Black-Scholes)"
        .Cells(auditRow, 1).Font.Bold = True
        .Cells(auditRow, 1).Interior.Color = RGB(0, 51, 102)
        .Cells(auditRow, 1).Font.Color = RGB(255, 255, 255)
        .Range(.Cells(auditRow, 1), .Cells(auditRow, 4)).Merge
        auditRow = auditRow + 2

        Dim inputs As Variant
        inputs = Array( _
            Array("Stock price at grant date", "$", "Stock price"), _
            Array("Exercise price", "$", "Per agreement"), _
            Array("Expected term (years)", "", "SAB 110"), _
            Array("Risk-free rate", "%", "Treasury rate"), _
            Array("Expected volatility", "%", "Historical"), _
            Array("Expected dividends", "%", "Dividend policy"))

        Dim inp As Variant
        For Each inp In inputs
            .Cells(auditRow, 1).Value = inp(0)
            .Cells(auditRow, 2).Value = "[Input]"
            .Cells(auditRow, 2).Interior.Color = RGB(255, 255, 204)
            .Cells(auditRow, 3).Value = inp(2)
            auditRow = auditRow + 1
        Next inp

        auditRow = auditRow + 2

        ' Testing checklist
        .Cells(auditRow, 1).Value = "ASC 718 COMPLIANCE CHECKLIST"
        .Cells(auditRow, 1).Font.Bold = True
        auditRow = auditRow + 2

        Dim checks As Variant
        checks = Array( _
            "Grant date properly determined", _
            "Fair value measured at grant date", _
            "Valuation model appropriate (Black-Scholes/Binomial)", _
            "Volatility assumption supportable", _
            "Expected term assumption reasonable", _
            "Risk-free rate from zero-coupon Treasury", _
            "Forfeitures estimated or actual method", _
            "Expense recognized over requisite service period", _
            "Modifications properly accounted for", _
            "Disclosures complete per ASC 718-10-50")

        Dim chk As Variant
        For Each chk In checks
            .Cells(auditRow, 1).Value = ChrW(9744) & " " & chk
            .Cells(auditRow, 3).Value = "[Y/N/NA]"
            .Cells(auditRow, 3).Interior.Color = RGB(255, 255, 204)
            auditRow = auditRow + 1
        Next chk

        .Columns("A").ColumnWidth = 45
        .Columns("B:I").ColumnWidth = 12

    End With

    MsgBox "Stock Compensation Testing Template Created!", vbInformation

End Sub
```

---

## Output Examples

> **Before relying on this output:** the layouts below are simplified illustrations with made-up data; the macro's own column headings and wording differ in places. A "PASS", "OK" or "RECONCILED" flag means only that two inputs agreed. It is not audit evidence that the inputs are right, and it does not replace the manual procedures listed as open.

### Equity_Audit Worksheet

The `AuditEquity` procedure generates a comprehensive worksheet:

```
┌─────────────────────────────────────────────────────────────────────────────────────┐
│ STOCKHOLDERS' EQUITY - AUDIT WORKPAPER                                              │
│ Period: December 31, 2024                                                           │
│ Prepared: AUDITOR on 02/15/2025 2:30:00 PM                                         │
├─────────────────────────────────────────────────────────────────────────────────────┤
│ TEST 1: EQUITY SCHEDULE TO GL RECONCILIATION                                        │
├────────────────┬────────────────────┬────────────────┬────────────────┬─────────────┤
│ Account        │ Description        │ GL Balance     │ Schedule       │ Status      │
├────────────────┼────────────────────┼────────────────┼────────────────┼─────────────┤
│ 3100           │ Common Stock       │ $125,000       │ $125,000       │ ✓ RECONCILED│
│ 3200           │ APIC               │ $1,875,000     │ $1,875,000     │ ✓ RECONCILED│
│ 3300           │ Retained Earnings  │ $4,250,000     │ $4,250,000     │ ✓ RECONCILED│
│ 3400           │ Treasury Stock     │ ($150,000)     │ ($150,000)     │ ✓ RECONCILED│
├────────────────┼────────────────────┼────────────────┼────────────────┼─────────────┤
│ TOTAL EQUITY   │                    │ $6,100,000     │ $6,100,000     │             │
└────────────────┴────────────────────┴────────────────┴────────────────┴─────────────┘
```

**TEST 2: EQUITY ROLLFORWARD**
```
┌───────────────────────────────────────────────────────────────────────────────────────────────────────────┐
│ TEST 2: EQUITY ROLLFORWARD                                                                                │
├──────────────────┬────────────┬────────────┬────────────┬────────────┬────────────┬────────────┬─────────┤
│ Account          │ PY Bal     │ Issuances  │ Repurchases│ Dividends  │ Net Inc    │ Expected   │ CY Bal  │
├──────────────────┼────────────┼────────────┼────────────┼────────────┼────────────┼────────────┼─────────┤
│ Common Stock     │ $100,000   │ $25,000    │ $0         │ $0         │ $0         │ $125,000   │ $125,000│
│ APIC             │ $1,500,000 │ $375,000   │ $0         │ $0         │ $0         │ $1,875,000 │$1,875,000│
│ Retained Earnings│ $3,800,000 │ $0         │ $0         │ $361,875   │ $811,875   │ $4,250,000 │$4,250,000│
│ Treasury Stock   │ ($100,000) │ $0         │ $50,000    │ $0         │ $0         │ ($150,000) │($150,000)│
└──────────────────┴────────────┴────────────┴────────────┴────────────┴────────────┴────────────┴─────────┘
```

**TEST 3: STOCK TRANSACTION TESTING**
```
┌─────────────────────────────────────────────────────────────────────────────────────────────────┐
│ TEST 3: STOCK TRANSACTION TESTING                                                               │
├────────────┬───────────┬──────────┬──────────┬───────────┬───────────┬───────────┬──────┬──────┤
│ Date       │ Type      │ Shares   │ Price    │ Total     │ C/S       │ APIC      │ Calc │ Auth?│
├────────────┼───────────┼──────────┼──────────┼───────────┼───────────┼───────────┼──────┼──────┤
│ 03/15/2024 │ Issuance  │ 15,000   │ $15.00   │ $225,000  │ $15,000   │ $210,000  │ ✓    │ YES  │
│ 06/30/2024 │ Issuance  │ 10,000   │ $17.50   │ $175,000  │ $10,000   │ $165,000  │ ✓    │ YES  │
│ 09/15/2024 │ Repurchase│ 2,500    │ $20.00   │ $50,000   │ N/A       │ N/A       │ ✓    │ YES  │
└────────────┴───────────┴──────────┴──────────┴───────────┴───────────┴───────────┴──────┴──────┘
```

*The example ties across tests: issuances of 25,000 shares add $25,000 to common stock (par $1) and $375,000 to APIC; the repurchase adds $50,000 to treasury stock.*

**TEST 4: RETAINED EARNINGS RECONCILIATION**
```
┌─────────────────────────────────────────────────────────────────────────────┐
│ TEST 4: RETAINED EARNINGS RECONCILIATION                                    │
├─────────────────────────────────────────┬───────────────────────────────────┤
│ Beginning Retained Earnings             │ [Enter from PY financials]    ▓▓▓ │
│ Add: Net Income                         │ [Enter from IS]               ▓▓▓ │
│ Less: Dividends Declared                │ [Enter]                       ▓▓▓ │
│ Less: Treasury Stock Charges to RE      │ [Enter]                       ▓▓▓ │
│ Other Adjustments                       │ [Enter]                       ▓▓▓ │
├─────────────────────────────────────────┼───────────────────────────────────┤
│ Calculated Ending RE                    │ [Formula]                         │
│ Per GL                                  │ [Enter]                       ▓▓▓ │
│ Difference                              │ [Formula]                         │
└─────────────────────────────────────────┴───────────────────────────────────┘
  (▓▓▓ = Yellow highlight for input cells)
```

**AUDIT SUMMARY**
```
┌─────────────────────────────────────────────────────────────────────────────┐
│ AUDIT SUMMARY                                                               │
├─────────────────────────────────────────────────────────────────────────────┤
│ Total Stockholders' Equity: $6,100,000                                      │
├─────────────────────────────────────────────────────────────────────────────┤
│ Procedures Performed:                                                       │
│   ✓ Schedule to GL reconciliation                                           │
│   ✓ Equity rollforward testing                                              │
│   ✓ Stock transaction testing                                               │
│   ☐ Board minutes review (manual)                                           │
│   ☐ Stock certificate inspection (manual)                                   │
│   ☐ Transfer agent confirmation (manual)                                    │
├─────────────────────────────────────────────────────────────────────────────┤
│ CONCLUSION: [Document conclusion]                                           │
└─────────────────────────────────────────────────────────────────────────────┘
```

### Dividend_Testing Worksheet

```
┌─────────────────────────────────────────────────────────────────────────────────────────────────────────────┐
│ DIVIDEND TESTING WORKPAPER                                                                                  │
│ Period: December 31, 2024                                                                                   │
├─────────────────────────────────────────────────────────────────────────────────────────────────────────────┤
│ DIVIDEND DECLARATIONS                                                                                       │
├────────────┬────────────┬────────────┬──────────┬───────────┬───────────┬─────────────┬────────────────────┤
│ Decl Date  │ Record Date│ Pay Date   │ Type     │ Per Share │ Shares O/S│ Total Div   │ Board Auth         │
├────────────┼────────────┼────────────┼──────────┼───────────┼───────────┼─────────────┼────────────────────┤
│ 03/15/2024 │ 03/31/2024 │ 04/15/2024 │ Cash     │ $0.75     │ 105,000   │ $78,750     │ ✓                  │
│ 06/15/2024 │ 06/30/2024 │ 07/15/2024 │ Cash     │ $0.75     │ 115,000   │ $86,250     │ ✓                  │
│ 09/15/2024 │ 09/30/2024 │ 10/15/2024 │ Cash     │ $0.75     │ 112,500   │ $84,375     │ ✓                  │
│ 12/15/2024 │ 12/31/2024 │ 01/15/2025 │ Cash     │ $1.00     │ 112,500   │ $112,500    │ ✓                  │
├────────────┴────────────┴────────────┴──────────┴───────────┴───────────┼─────────────┼────────────────────┤
│                                                              TOTAL      │ $361,875    │                    │
└─────────────────────────────────────────────────────────────────────────┴─────────────┴────────────────────┘
```

*Shares outstanding are net of treasury shares (the example assumes 90,000 outstanding at the start of the year). The $361,875 total agrees to the retained earnings rollforward above.*

---

## Key Equity Components

| Component | Audit Focus |
|-----------|------------|
| **Common Stock** | Par value, authorized vs. issued shares |
| **Preferred Stock** | Terms, liquidation preference, conversion |
| **APIC** | Premium over par calculation |
| **Retained Earnings** | Rollforward, dividend restrictions |
| **Treasury Stock** | Cost vs. par method, reissuances |
| **AOCI** | Pension, FX translation, available-for-sale **debt** securities, cash flow hedges |
| **NCI** | Subsidiary ownership changes |

---

## Documents to Obtain

- Articles of incorporation (authorized shares)
- Board minutes (dividends, stock issuances)
- Stock certificate books or transfer agent reports
- Stock option plans and grant agreements
- Treasury stock transaction support
- Prior year audited financial statements

---

[⬅️ Back to FS Auditing](../README.md) | [⬅️ Debt](./debt.md)
