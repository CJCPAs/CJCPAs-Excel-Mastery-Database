# Intangible Assets Audit VBA

*Educational only, provided "as is." Not professional advice. Back up your file before you run a macro. See the [full disclaimer](../../../README.md#important-disclaimer).*

> **Intangibles Testing** - VBA starting points for auditing goodwill and other intangible assets per GAAS/GAAP (ASC 350)

---

## Account Overview

| Item | Description |
|------|-------------|
| **GL Accounts** | 1800-1899 (typically; cost and accumulated amortization) |
| **Assertions** | Existence, Rights, Valuation, Presentation |
| **Risk Level** | Moderate-High (impairment and useful lives are estimates) |
| **Key Standards** | ASC 350 (Goodwill and Other), ASC 360-10 (impairment of finite-lived assets), ASC 805 (assets acquired in a business combination) |

---

## Required Inputs

### Input Sheet 1: `GL_Detail`
General ledger detail for intangible asset and accumulated amortization accounts

`GL_Detail` needs an opening-balance line per account (or all activity since inception) for balances to tie. See the [standard format](../README.md#gl-detail-format-required-for-all-modules).

### Input Sheet 2: `Intangibles_Schedule`
One row per asset

| Column | Header | Example |
|--------|--------|---------|
| A | `Asset_ID` | INT-001 |
| B | `Description` | Customer list |
| C | `Type` | Finite |
| D | `Acquired_Date` | 07/01/2022 |
| E | `Cost` | 600000 |
| F | `Useful_Life_Months` | 120 |
| G | `PY_Accum_Amort` | 150000 |
| H | `CY_Amortization` | 60000 |
| I | `CY_Impairment` | 0 |
| J | `Net_Carrying` | 390000 |

**`Type` decides how the row is tested:**

| Type | Use it for | Amortized? |
|------|------------|------------|
| `Finite` | Customer lists, patents, licenses, noncompete agreements | Yes, over the useful life |
| `Indefinite` | Some trade names and renewable licenses | No; tested for impairment at least annually |
| `Goodwill` | Goodwill under the general model | No; tested for impairment at least annually |
| `Goodwill-Amortized` | Goodwill of a private company or not-for-profit that elected the accounting alternative | Yes, straight-line over 10 years or less |

After an impairment, the reduced carrying amount becomes the new cost basis. In later years, enter that amount as `Cost`, the first day of the first month amortized on the new amount as `Acquired_Date` (01/01 of the next year for a December 31 impairment), the remaining life in months, and restart `PY_Accum_Amort` from that date.

---

## Audit Procedures

Set `yearEnd`, `GL_PREFIX`, and `TOLERANCE` before running.

```vba
Sub AuditIntangibles()
    '================================================
    ' INTANGIBLE ASSETS - AUDIT MODULE
    '
    ' INPUTS REQUIRED:
    '   - Sheet "GL_Detail" with intangible asset transactions
    '   - Sheet "Intangibles_Schedule" with one row per asset
    '
    ' OUTPUTS:
    '   - Creates "Intangibles_Audit" worksheet
    '   - Reconciles the schedule to the GL
    '   - Recalculates current-year amortization (straight-line)
    '   - Rolls each asset forward to its carrying amount
    '   - Flags items for the impairment and useful-life review
    '   - Schedules amortization for the next five years
    '
    ' ASSERTIONS TESTED:
    '   - Valuation (amortization, carrying amount)
    '   - Presentation (five-year amortization disclosure)
    '   Existence and rights need contracts, registrations, and deal documents.
    '================================================

    ' PERIOD END - SET THIS for each engagement (default: last completed calendar year-end)
    Dim yearEnd As Date
    yearEnd = DateSerial(Year(Date) - 1, 12, 31)

    ' Placeholders - set for each engagement
    Const GL_PREFIX As String = "18"      ' All intangible cost and accumulated amortization accounts
    Const TOLERANCE As Double = 100       ' Recalculation differences below this are passed

    Dim wsGL As Worksheet
    Dim wsInt As Worksheet
    Dim wsAudit As Worksheet
    Dim lastRow As Long, i As Long, y As Long
    Dim auditRow As Long, firstRow As Long

    On Error Resume Next
    Set wsGL = ThisWorkbook.Sheets("GL_Detail")
    Set wsInt = ThisWorkbook.Sheets("Intangibles_Schedule")
    On Error GoTo 0

    If wsGL Is Nothing Or wsInt Is Nothing Then
        MsgBox "GL_Detail and Intangibles_Schedule sheets required.", vbCritical
        Exit Sub
    End If

    ' Excel asks before deleting a prior copy (any notes typed on it are lost). Cancel keeps it and stops the macro.
    On Error Resume Next
    ThisWorkbook.Sheets("Intangibles_Audit").Delete
    Set wsAudit = ThisWorkbook.Sheets("Intangibles_Audit")
    On Error GoTo 0
    If Not wsAudit Is Nothing Then Exit Sub

    Set wsAudit = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
    wsAudit.Name = "Intangibles_Audit"

    Application.ScreenUpdating = False

    Dim yearStart As Date
    yearStart = DateAdd("yyyy", -1, yearEnd + 1)

    wsAudit.Range("A1").Value = "INTANGIBLE ASSETS - AUDIT WORKPAPER"
    wsAudit.Range("A1").Font.Bold = True
    wsAudit.Range("A1").Font.Size = 14
    wsAudit.Range("A2").Value = "Period: " & Format(yearEnd, "mmmm d, yyyy")
    wsAudit.Range("A3").Value = "Prepared: " & Environ("USERNAME") & " on " & Now
    auditRow = 5

    ' ========================================
    ' TEST 1: SCHEDULE TO GL RECONCILIATION
    ' ========================================
    Dim glNet As Double, schedNet As Double

    lastRow = wsGL.Cells(wsGL.Rows.Count, "A").End(xlUp).Row
    For i = 2 To lastRow
        If Left(CStr(wsGL.Cells(i, 3).Value), Len(GL_PREFIX)) = GL_PREFIX And _
           OnOrBeforePeriodEnd(wsGL.Cells(i, 1).Value, yearEnd) Then
            glNet = glNet + NumOrZero(wsGL.Cells(i, 6).Value) - NumOrZero(wsGL.Cells(i, 7).Value)
        End If
    Next i

    lastRow = wsInt.Cells(wsInt.Rows.Count, "A").End(xlUp).Row
    For i = 2 To lastRow
        schedNet = schedNet + NumOrZero(wsInt.Cells(i, 10).Value)
    Next i

    WriteBar wsAudit, auditRow, "TEST 1: SCHEDULE TO GL RECONCILIATION (NET CARRYING AMOUNT)", 9
    auditRow = auditRow + 1
    WriteHeads wsAudit, auditRow, Array("GL Net", "Schedule Net", "Difference", "Status")
    auditRow = auditRow + 1
    wsAudit.Cells(auditRow, 1).Value = glNet
    wsAudit.Cells(auditRow, 2).Value = schedNet
    wsAudit.Cells(auditRow, 3).Value = glNet - schedNet
    WriteFlag wsAudit.Cells(auditRow, 4), Abs(glNet - schedNet) < 1, "RECONCILED", "DIFFERENCE"
    wsAudit.Range(wsAudit.Cells(auditRow, 1), wsAudit.Cells(auditRow, 3)).NumberFormat = "#,##0;(#,##0);-"
    auditRow = auditRow + 3

    ' ========================================
    ' TEST 2: AMORTIZATION RECALCULATION
    ' ========================================
    WriteBar wsAudit, auditRow, "TEST 2: AMORTIZATION RECALCULATION (STRAIGHT-LINE, FULL MONTH IN MONTH ACQUIRED)", 9
    auditRow = auditRow + 1
    WriteHeads wsAudit, auditRow, Array("Asset ID", "Description", "Cost", "Life (Mo)", "Mo in Year", "Expected", "Per Schedule", "Difference", "Status")
    auditRow = auditRow + 1
    firstRow = auditRow

    Dim assetType As String, amortizes As Boolean
    Dim cost As Double, life As Double, expected As Double, booked As Double
    Dim moBefore As Double, moThrough As Double, moYear As Double

    For i = 2 To lastRow
        assetType = UCase(Trim(CStr(wsInt.Cells(i, 3).Value)))
        amortizes = (assetType = "FINITE" Or assetType = "GOODWILL-AMORTIZED")
        cost = NumOrZero(wsInt.Cells(i, 5).Value)
        life = NumOrZero(wsInt.Cells(i, 6).Value)
        booked = NumOrZero(wsInt.Cells(i, 8).Value)
        expected = 0
        moYear = 0

        If amortizes And life > 0 And IsDate(wsInt.Cells(i, 4).Value) Then
            moBefore = MonthsThrough(wsInt.Cells(i, 4).Value, yearStart - 1, life)
            moThrough = MonthsThrough(wsInt.Cells(i, 4).Value, yearEnd, life)
            moYear = moThrough - moBefore
            expected = Round(cost / life * moYear, 2)
        End If

        wsAudit.Cells(auditRow, 1).Value = wsInt.Cells(i, 1).Value
        wsAudit.Cells(auditRow, 2).Value = wsInt.Cells(i, 2).Value
        wsAudit.Cells(auditRow, 3).Value = cost
        wsAudit.Cells(auditRow, 4).Value = life
        wsAudit.Cells(auditRow, 5).Value = moYear
        wsAudit.Cells(auditRow, 6).Value = expected
        wsAudit.Cells(auditRow, 7).Value = booked
        wsAudit.Cells(auditRow, 8).Value = booked - expected

        If amortizes And (life <= 0 Or Not IsDate(wsInt.Cells(i, 4).Value)) Then
            WriteFlag wsAudit.Cells(auditRow, 9), False, "", "LIFE OR DATE MISSING"
        ElseIf NumOrZero(wsInt.Cells(i, 9).Value) <> 0 Then
            WriteFlag wsAudit.Cells(auditRow, 9), False, "", "IMPAIRED - RECALC MANUALLY"
        ElseIf Not amortizes And booked <> 0 Then
            WriteFlag wsAudit.Cells(auditRow, 9), False, "", "AMORTIZED - CHECK TYPE"
        ElseIf Not amortizes Then
            wsAudit.Cells(auditRow, 9).Value = "NOT AMORTIZED"
        Else
            WriteFlag wsAudit.Cells(auditRow, 9), Abs(booked - expected) <= TOLERANCE, "AGREES", "DIFFERENCE"
        End If
        auditRow = auditRow + 1
    Next i

    wsAudit.Cells(auditRow, 1).Value = "TOTAL"
    wsAudit.Cells(auditRow, 3).Value = Application.WorksheetFunction.Sum(wsAudit.Range(wsAudit.Cells(firstRow, 3), wsAudit.Cells(auditRow - 1, 3)))
    wsAudit.Cells(auditRow, 6).Value = Application.WorksheetFunction.Sum(wsAudit.Range(wsAudit.Cells(firstRow, 6), wsAudit.Cells(auditRow - 1, 6)))
    wsAudit.Cells(auditRow, 7).Value = Application.WorksheetFunction.Sum(wsAudit.Range(wsAudit.Cells(firstRow, 7), wsAudit.Cells(auditRow - 1, 7)))
    wsAudit.Cells(auditRow, 8).Value = wsAudit.Cells(auditRow, 7).Value - wsAudit.Cells(auditRow, 6).Value
    wsAudit.Range(wsAudit.Cells(auditRow, 1), wsAudit.Cells(auditRow, 9)).Font.Bold = True
    wsAudit.Range(wsAudit.Cells(firstRow, 3), wsAudit.Cells(auditRow, 8)).NumberFormat = "#,##0;(#,##0);-"
    auditRow = auditRow + 3

    ' ========================================
    ' TEST 3: ROLLFORWARD BY ASSET
    ' ========================================
    WriteBar wsAudit, auditRow, "TEST 3: ROLLFORWARD BY ASSET", 9
    auditRow = auditRow + 1
    WriteHeads wsAudit, auditRow, Array("Asset ID", "Cost", "PY Accum Amort", "CY Amort", "CY Impairment", "Expected Net", "Per Schedule", "Difference", "Status")
    auditRow = auditRow + 1
    firstRow = auditRow

    Dim rollNet As Double
    For i = 2 To lastRow
        rollNet = NumOrZero(wsInt.Cells(i, 5).Value) - NumOrZero(wsInt.Cells(i, 7).Value) - _
                  NumOrZero(wsInt.Cells(i, 8).Value) - NumOrZero(wsInt.Cells(i, 9).Value)

        wsAudit.Cells(auditRow, 1).Value = wsInt.Cells(i, 1).Value
        wsAudit.Cells(auditRow, 2).Value = NumOrZero(wsInt.Cells(i, 5).Value)
        wsAudit.Cells(auditRow, 3).Value = NumOrZero(wsInt.Cells(i, 7).Value)
        wsAudit.Cells(auditRow, 4).Value = NumOrZero(wsInt.Cells(i, 8).Value)
        wsAudit.Cells(auditRow, 5).Value = NumOrZero(wsInt.Cells(i, 9).Value)
        wsAudit.Cells(auditRow, 6).Value = rollNet
        wsAudit.Cells(auditRow, 7).Value = NumOrZero(wsInt.Cells(i, 10).Value)
        wsAudit.Cells(auditRow, 8).Value = NumOrZero(wsInt.Cells(i, 10).Value) - rollNet

        If rollNet < -0.5 Then
            WriteFlag wsAudit.Cells(auditRow, 9), False, "", "NEGATIVE BALANCE"
        Else
            WriteFlag wsAudit.Cells(auditRow, 9), Abs(NumOrZero(wsInt.Cells(i, 10).Value) - rollNet) < 1, "FOOTS", "DOES NOT FOOT"
        End If
        auditRow = auditRow + 1
    Next i
    If auditRow > firstRow Then
        wsAudit.Range(wsAudit.Cells(firstRow, 2), wsAudit.Cells(auditRow - 1, 8)).NumberFormat = "#,##0;(#,##0);-"
    End If
    auditRow = auditRow + 2

    ' ========================================
    ' TEST 4: ITEMS FOR IMPAIRMENT AND USEFUL-LIFE REVIEW
    ' ========================================
    WriteBar wsAudit, auditRow, "TEST 4: ITEMS FOR IMPAIRMENT AND USEFUL-LIFE REVIEW", 9
    auditRow = auditRow + 1
    WriteHeads wsAudit, auditRow, Array("Asset ID", "Description", "Net Carrying", "Follow-up")
    auditRow = auditRow + 1

    Dim net As Double, note As String
    For i = 2 To lastRow
        assetType = UCase(Trim(CStr(wsInt.Cells(i, 3).Value)))
        life = NumOrZero(wsInt.Cells(i, 6).Value)
        net = NumOrZero(wsInt.Cells(i, 10).Value)
        note = ""

        Select Case assetType
            Case "GOODWILL"
                note = "Obtain the annual goodwill impairment test; ask about events since the test date"
            Case "INDEFINITE"
                note = "Obtain the annual impairment test; confirm the life is still indefinite"
            Case "GOODWILL-AMORTIZED"
                note = "Confirm the private company / not-for-profit alternative was elected"
                If life > 120 Then note = note & "; LIFE EXCEEDS 10 YEARS"
            Case "FINITE"
                If net > 0 And life > 0 And IsDate(wsInt.Cells(i, 4).Value) Then
                    moThrough = MonthsThrough(wsInt.Cells(i, 4).Value, yearEnd, life)
                    If life - moThrough <= 0 Then
                        note = "Life has ended but a balance remains: test for write-off"
                    ElseIf life - moThrough <= 12 Then
                        note = "Fully amortizes within 12 months: ask whether it is still used or renewed"
                    End If
                ElseIf Abs(net) < 1 Then
                    note = "Fully amortized: ask whether it is still in use; remove cost and accumulated amortization if not"
                End If
            Case Else
                note = "Type not recognized: use Finite, Indefinite, Goodwill, or Goodwill-Amortized"
        End Select

        If note <> "" Then
            wsAudit.Cells(auditRow, 1).Value = wsInt.Cells(i, 1).Value
            wsAudit.Cells(auditRow, 2).Value = wsInt.Cells(i, 2).Value
            wsAudit.Cells(auditRow, 3).Value = net
            wsAudit.Cells(auditRow, 3).NumberFormat = "#,##0;(#,##0);-"
            wsAudit.Cells(auditRow, 4).Value = note
            wsAudit.Cells(auditRow, 4).Interior.Color = RGB(255, 235, 156)
            auditRow = auditRow + 1
        End If
    Next i
    auditRow = auditRow + 2

    ' ========================================
    ' TEST 5: AMORTIZATION FOR THE NEXT FIVE YEARS
    ' ========================================
    WriteBar wsAudit, auditRow, "TEST 5: ESTIMATED AMORTIZATION, NEXT FIVE FISCAL YEARS (COMPARE TO THE NOTE)", 9
    auditRow = auditRow + 1
    WriteHeads wsAudit, auditRow, Array("Fiscal Year Ending", "Estimated Amortization")
    auditRow = auditRow + 1

    Dim fyEnd As Date, fyPrior As Date, yearTotal As Double
    For y = 1 To 5
        fyEnd = DateAdd("yyyy", y, yearEnd + 1) - 1
        fyPrior = DateAdd("yyyy", y - 1, yearEnd + 1) - 1
        yearTotal = 0
        For i = 2 To lastRow
            assetType = UCase(Trim(CStr(wsInt.Cells(i, 3).Value)))
            life = NumOrZero(wsInt.Cells(i, 6).Value)
            If (assetType = "FINITE" Or assetType = "GOODWILL-AMORTIZED") And life > 0 And _
               IsDate(wsInt.Cells(i, 4).Value) Then
                yearTotal = yearTotal + NumOrZero(wsInt.Cells(i, 5).Value) / life * _
                    (MonthsThrough(wsInt.Cells(i, 4).Value, fyEnd, life) - _
                     MonthsThrough(wsInt.Cells(i, 4).Value, fyPrior, life))
            End If
        Next i
        wsAudit.Cells(auditRow, 1).Value = fyEnd
        wsAudit.Cells(auditRow, 1).NumberFormat = "mm/dd/yyyy"
        wsAudit.Cells(auditRow, 2).Value = Round(yearTotal, 2)
        wsAudit.Cells(auditRow, 2).NumberFormat = "#,##0;(#,##0);-"
        auditRow = auditRow + 1
    Next y
    auditRow = auditRow + 2

    ' ========================================
    ' OPEN MANUAL PROCEDURES
    ' ========================================
    WriteBar wsAudit, auditRow, "MANUAL PROCEDURES STILL OPEN", 9
    auditRow = auditRow + 1
    Dim openItem As Variant
    For Each openItem In Array( _
        "Read acquisition, license, and registration documents for new assets", _
        "Evaluate management's impairment tests and the assumptions in them", _
        "Evaluate useful lives against contract terms and actual use", _
        "Compare the note disclosures to this schedule", _
        "CONCLUSION: [Document conclusion]")
        wsAudit.Cells(auditRow, 1).Value = "[  ] " & openItem
        auditRow = auditRow + 1
    Next openItem

    wsAudit.Columns("A").ColumnWidth = 20
    wsAudit.Columns("B").ColumnWidth = 26
    wsAudit.Columns("C:H").ColumnWidth = 15
    wsAudit.Columns("I").ColumnWidth = 28

    Application.ScreenUpdating = True
    MsgBox "Intangibles worksheet created. Review the flags and complete the open procedures.", vbInformation

End Sub

' Months of amortization from the acquisition month through a date, limited to the asset's life
Private Function MonthsThrough(ByVal startDate As Date, ByVal throughDate As Date, ByVal lifeMonths As Double) As Double
    Dim m As Double
    m = (Year(throughDate) - Year(startDate)) * 12 + Month(throughDate) - Month(startDate) + 1
    If m < 0 Then m = 0
    If m > lifeMonths Then m = lifeMonths
    MonthsThrough = m
End Function

' True when a GL line falls on or before a date. Lines with no valid date
' (for example an opening-balance row) are included rather than silently dropped.
Private Function OnOrBeforePeriodEnd(ByVal glDate As Variant, ByVal periodEnd As Date) As Boolean
    If IsDate(glDate) Then
        OnOrBeforePeriodEnd = (CDate(glDate) < periodEnd + 1)
    Else
        OnOrBeforePeriodEnd = True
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

---

## Test It First: Sample Data and Expected Result

Enter these rows, change the date line to `yearEnd = DateSerial(2025, 12, 31)`, run the macro, and compare your output with the tables below. The data is made up. `INT-004` contains a planted error.

**`Intangibles_Schedule`** (headers in row 1)

| Asset_ID | Description | Type | Acquired_Date | Cost | Useful_Life_Months | PY_Accum_Amort | CY_Amortization | CY_Impairment | Net_Carrying |
|---|---|---|---|---|---|---|---|---|---|
| INT-001 | Customer list | Finite | 07/01/2022 | 600000 | 120 | 150000 | 60000 | 0 | 390000 |
| INT-002 | Patent | Finite | 04/15/2025 | 180000 | 180 | 0 | 9000 | 0 | 171000 |
| INT-003 | Software license | Finite | 10/01/2022 | 96000 | 36 | 72000 | 24000 | 0 | 0 |
| INT-004 | Noncompete agreement | Finite | 01/01/2024 | 150000 | 60 | 30000 | 25000 | 0 | 95000 |
| INT-005 | Trade name | Indefinite | 07/01/2022 | 250000 |  | 0 | 0 | 0 | 250000 |
| INT-006 | Goodwill | Goodwill | 07/01/2022 | 900000 |  | 0 | 0 | 0 | 900000 |

**`GL_Detail`** (headers in row 1)

| Date | JE_Number | Account | Account_Name | Description | Debit | Credit | Source |
|---|---|---|---|---|---|---|---|
| 01/01/2025 | OB-1 | 1800 | Intangibles - Cost | Opening balance | 1996000 |  | GL |
| 01/01/2025 | OB-2 | 1890 | Accumulated Amortization | Opening balance |  | 252000 | GL |
| 04/15/2025 | JE-0412 | 1800 | Intangibles - Cost | Patent acquired | 180000 |  | AP |
| 12/31/2025 | JE-1231 | 1890 | Accumulated Amortization | 2025 amortization |  | 118000 | GL |
| 12/31/2025 | JE-1231 | 6750 | Amortization Expense | 2025 amortization | 118000 |  | GL |

> **Before relying on this output:** a "RECONCILED", "AGREES" or "WITHIN TOLERANCE" flag means only that two inputs agreed. It is not audit evidence that the inputs are right, and it does not replace the manual procedures listed as open. The macro was run on this test data in LibreOffice's VBA-compatible mode, not in Excel; run the same check in your copy of Excel first.

**TEST 1: SCHEDULE TO GL RECONCILIATION**

| GL Net | Schedule Net | Difference | Status |
|---|---|---|---|
| 1,806,000 | 1,806,000 | - | RECONCILED |

**TEST 2: AMORTIZATION RECALCULATION**

| Asset ID | Description | Cost | Life (Mo) | Mo in Year | Expected | Per Schedule | Difference | Status |
|---|---|---|---|---|---|---|---|---|
| INT-001 | Customer list | 600,000 | 120 | 12 | 60,000 | 60,000 | - | AGREES |
| INT-002 | Patent | 180,000 | 180 | 9 | 9,000 | 9,000 | - | AGREES |
| INT-003 | Software license | 96,000 | 36 | 9 | 24,000 | 24,000 | - | AGREES |
| INT-004 | Noncompete agreement | 150,000 | 60 | 12 | 30,000 | 25,000 | (5,000) | DIFFERENCE |
| INT-005 | Trade name | 250,000 | - | - | - | - | - | NOT AMORTIZED |
| INT-006 | Goodwill | 900,000 | - | - | - | - | - | NOT AMORTIZED |
| TOTAL |  | 2,176,000 |  |  | 123,000 | 118,000 | (5,000) |  |

`INT-004` should amortize at $150,000 / 60 = $2,500 a month, or $30,000 for the year. The schedule shows $25,000, two months short. Test 1 still says RECONCILED because the GL carries the same error. That is why both tests are needed.

`INT-003` ran for only 9 months in 2025: 36 months from October 2022 end in September 2025.

**TEST 4: ITEMS FOR REVIEW**

| Asset ID | Description | Net Carrying | Follow-up |
|---|---|---|---|
| INT-003 | Software license | - | Fully amortized: ask whether it is still in use; remove cost and accumulated amortization if not |
| INT-005 | Trade name | 250,000 | Obtain the annual impairment test; confirm the life is still indefinite |
| INT-006 | Goodwill | 900,000 | Obtain the annual goodwill impairment test; ask about events since the test date |

**TEST 5: ESTIMATED AMORTIZATION, NEXT FIVE FISCAL YEARS**

| Fiscal Year Ending | Estimated Amortization |
|---|---|
| 12/31/2026 | 102,000 |
| 12/31/2027 | 102,000 |
| 12/31/2028 | 102,000 |
| 12/31/2029 | 72,000 |
| 12/31/2030 | 72,000 |

GAAP requires disclosure of estimated amortization expense for each of the five succeeding fiscal years (ASC 350-30-50-2). The $30,000 drop in 2029 is the noncompete reaching the end of its life in December 2028. The estimate uses cost divided by life, so it does not add back the $5,000 that was under-recorded in 2025.

Test 3 (rollforward) shows FOOTS on all six rows, for a total net carrying amount of $1,806,000.

---

## What the Macro Cannot Tell You

| Question | Audit Response |
|----------|----------------|
| **Is the asset impaired?** | Goodwill and indefinite-lived assets need a test at least annually and when events suggest impairment (ASC 350-20-35, 350-30-35). Finite-lived assets are tested when indicators exist (ASC 360-10-35-21). Obtain management's analysis and challenge its forecasts and discount rate |
| **Is the useful life right?** | Compare it with the contract term, renewal history, and customer attrition. A changed life is a change in estimate, applied prospectively (ASC 250) |
| **Should it be on the books at all?** | Most internally generated intangibles are expensed as incurred. Ask for the purchase agreement or valuation report behind each addition |
| **Does the client own it?** | Read registrations and licenses; look for liens in the debt agreements |
| **Is straight-line appropriate?** | GAAP asks for the pattern in which the benefits are consumed when it can be reliably determined, otherwise straight-line. Recalculate accelerated patterns by hand |

---

[⬅️ Back to FS Auditing](../README.md) | [⬅️ PP&E](./ppe.md) | [➡️ Accounts Payable](./accounts-payable.md)
