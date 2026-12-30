# Depreciation & Amortization Expense Audit VBA

*Educational only, provided "as is." Not professional advice. Back up your file before you run a macro. See the [full disclaimer](../../../README.md#important-disclaimer).*

> **Depreciation Testing** - VBA starting points for auditing depreciation and amortization expense per GAAS/GAAP (ASC 360, ASC 350)

---

## Account Overview

| Item | Description |
|------|-------------|
| **GL Accounts** | 6700-6749 (depreciation), 6750-6799 (amortization) (assumed; the macro looks for accounts starting 670 and 675) |
| **Assertions** | Accuracy, Completeness, Classification |
| **Risk Level** | Low-Moderate (routine calculation, but lives and salvage values are estimates) |
| **Key Standards** | ASC 360-10-35 (Depreciation), ASC 350-30-35 (Amortization), ASC 250 (Changes in Estimates) |

**How this differs from the [PP&E page](../balance-sheet/ppe.md):** that macro checks *accumulated* depreciation for up to 10 assets on the balance sheet side. This one recalculates the *current-year expense* for every straight-line and double-declining asset and ties it to the income statement.

---

## Required Inputs

### Input Sheet 1: `GL_Detail`
General ledger detail for the expense accounts, exported **before** year-end closing entries. See the [standard format](../README.md#gl-detail-format-required-for-all-modules).

### Input Sheet 2: `Depreciation_Schedule`
One row per asset, including assets sold during the year

| Column | Header | Example |
|--------|--------|---------|
| A | `Asset_ID` | FA-010 |
| B | `Description` | Delivery truck |
| C | `Category` | Vehicles |
| D | `In_Service_Date` | 01/10/2021 |
| E | `Cost` | 125000 |
| F | `Salvage` | 5000 |
| G | `Useful_Life` | 5 (years) |
| H | `Method` | SL or DDB; anything else is flagged for manual work |
| I | `PY_Accum_Depr` | 94000 |
| J | `CY_Depreciation` | 24000 |
| K | `Disposal_Date` | blank if still held |

Use **book** depreciation, not the tax (MACRS) report.

### Input Sheet 3: `Intangibles_Schedule` (optional)
Same layout as the [Intangible Assets page](../balance-sheet/intangibles.md). If it is present, the macro ties amortization expense to it.

---

## Audit Procedures

Set `yearEnd`, the account prefixes, `TOLERANCE`, and `COUNT_FIRST_MONTH` (the client's convention for the month an asset is placed in service) before running.

```vba
Sub AuditDepreciation()
    '================================================
    ' DEPRECIATION & AMORTIZATION EXPENSE - AUDIT MODULE
    '
    ' INPUTS REQUIRED:
    '   - Sheet "GL_Detail" with the year's expense entries
    '   - Sheet "Depreciation_Schedule" with one row per asset
    '   - Sheet "Intangibles_Schedule" (optional) to tie amortization
    '
    ' OUTPUTS:
    '   - Creates "Depreciation_Audit" worksheet
    '   - Ties the expense in the GL to the schedules
    '   - Recalculates the year's expense for every SL and DDB asset
    '   - Compares useful lives within each category
    '   - Shows the expense by month to find missed or doubled entries
    '
    ' ASSERTIONS TESTED:
    '   - Accuracy (recalculation)
    '   - Completeness (tie-out, months with no entry)
    '   Useful lives and salvage values are estimates: evaluate them yourself.
    '================================================

    ' PERIOD END - SET THIS for each engagement (default: last completed calendar year-end)
    Dim yearEnd As Date
    yearEnd = DateSerial(Year(Date) - 1, 12, 31)

    ' Placeholders - set for each engagement
    Const DEPR_PREFIX As String = "670"      ' Depreciation expense accounts
    Const AMORT_PREFIX As String = "675"     ' Amortization expense accounts
    Const TOLERANCE As Double = 100          ' Recalculation differences below this are passed
    Const MONTH_SWING As Double = 0.25       ' Flag a month this far from the average month
    Const COUNT_FIRST_MONTH As Boolean = False   ' True = full month in the month placed in service
                                                 ' False = starts the following month (as on the PP&E page)

    Dim wsGL As Worksheet
    Dim wsDep As Worksheet
    Dim wsInt As Worksheet
    Dim wsAudit As Worksheet
    Dim lastRow As Long, i As Long, j As Long, m As Long
    Dim auditRow As Long, firstRow As Long

    On Error Resume Next
    Set wsGL = ThisWorkbook.Sheets("GL_Detail")
    Set wsDep = ThisWorkbook.Sheets("Depreciation_Schedule")
    Set wsInt = ThisWorkbook.Sheets("Intangibles_Schedule")
    On Error GoTo 0

    If wsGL Is Nothing Or wsDep Is Nothing Then
        MsgBox "GL_Detail and Depreciation_Schedule sheets required.", vbCritical
        Exit Sub
    End If

    ' Excel asks before deleting a prior copy (any notes typed on it are lost). Cancel keeps it and stops the macro.
    On Error Resume Next
    ThisWorkbook.Sheets("Depreciation_Audit").Delete
    Set wsAudit = ThisWorkbook.Sheets("Depreciation_Audit")
    On Error GoTo 0
    If Not wsAudit Is Nothing Then Exit Sub

    Set wsAudit = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
    wsAudit.Name = "Depreciation_Audit"

    Application.ScreenUpdating = False

    Dim yearStart As Date
    yearStart = DateAdd("yyyy", -1, yearEnd + 1)

    wsAudit.Range("A1").Value = "DEPRECIATION & AMORTIZATION EXPENSE - AUDIT WORKPAPER"
    wsAudit.Range("A1").Font.Bold = True
    wsAudit.Range("A1").Font.Size = 14
    wsAudit.Range("A2").Value = "Period: " & Format(yearEnd, "mmmm d, yyyy")
    wsAudit.Range("A3").Value = "Prepared: " & Environ("USERNAME") & " on " & Now
    auditRow = 5

    ' ========================================
    ' TEST 1: EXPENSE TIE-OUT
    ' ========================================
    Dim glDepr As Double, glAmort As Double, schedDepr As Double, schedAmort As Double
    Dim monthly(1 To 12) As Double
    Dim acct As String, amt As Double

    lastRow = wsGL.Cells(wsGL.Rows.Count, "A").End(xlUp).Row
    For i = 2 To lastRow
        If InAuditYear(wsGL.Cells(i, 1).Value, yearEnd) Then
            acct = CStr(wsGL.Cells(i, 3).Value)
            amt = NumOrZero(wsGL.Cells(i, 6).Value) - NumOrZero(wsGL.Cells(i, 7).Value)
            If Left(acct, Len(DEPR_PREFIX)) = DEPR_PREFIX Then
                glDepr = glDepr + amt
                If IsDate(wsGL.Cells(i, 1).Value) Then
                    m = DateDiff("m", yearStart, wsGL.Cells(i, 1).Value) + 1
                    If m >= 1 And m <= 12 Then monthly(m) = monthly(m) + amt
                End If
            ElseIf Left(acct, Len(AMORT_PREFIX)) = AMORT_PREFIX Then
                glAmort = glAmort + amt
            End If
        End If
    Next i

    lastRow = wsDep.Cells(wsDep.Rows.Count, "A").End(xlUp).Row
    For i = 2 To lastRow
        schedDepr = schedDepr + NumOrZero(wsDep.Cells(i, 10).Value)
    Next i

    WriteBar wsAudit, auditRow, "TEST 1: EXPENSE TIE-OUT", 10
    auditRow = auditRow + 1
    WriteHeads wsAudit, auditRow, Array("Expense", "Per GL", "Per Schedule", "Difference", "Status")
    auditRow = auditRow + 1
    wsAudit.Cells(auditRow, 1).Value = "Depreciation"
    wsAudit.Cells(auditRow, 2).Value = glDepr
    wsAudit.Cells(auditRow, 3).Value = schedDepr
    wsAudit.Cells(auditRow, 4).Value = glDepr - schedDepr
    WriteFlag wsAudit.Cells(auditRow, 5), Abs(glDepr - schedDepr) < 1, "RECONCILED", "DIFFERENCE"
    auditRow = auditRow + 1
    wsAudit.Cells(auditRow, 1).Value = "Amortization"
    wsAudit.Cells(auditRow, 2).Value = glAmort
    If wsInt Is Nothing Then
        wsAudit.Cells(auditRow, 5).Value = "NOT TESTED - no Intangibles_Schedule sheet"
    Else
        For i = 2 To wsInt.Cells(wsInt.Rows.Count, "A").End(xlUp).Row
            schedAmort = schedAmort + NumOrZero(wsInt.Cells(i, 8).Value)
        Next i
        wsAudit.Cells(auditRow, 3).Value = schedAmort
        wsAudit.Cells(auditRow, 4).Value = glAmort - schedAmort
        WriteFlag wsAudit.Cells(auditRow, 5), Abs(glAmort - schedAmort) < 1, "RECONCILED", "DIFFERENCE"
    End If
    wsAudit.Range(wsAudit.Cells(auditRow - 1, 2), wsAudit.Cells(auditRow, 4)).NumberFormat = "#,##0;(#,##0);-"
    auditRow = auditRow + 3

    ' ========================================
    ' TEST 2: RECALCULATION BY ASSET
    ' ========================================
    WriteBar wsAudit, auditRow, "TEST 2: RECALCULATION BY ASSET", 10
    auditRow = auditRow + 1
    WriteHeads wsAudit, auditRow, Array("Asset ID", "Description", "Cost", "Life (Yrs)", "Method", "Mo in Year", "Expected", "Per Schedule", "Difference", "Status")
    auditRow = auditRow + 1
    firstRow = auditRow

    Dim cost As Double, salvage As Double, lifeYears As Double, pyAccum As Double
    Dim booked As Double, expected As Double, leftToTake As Double
    Dim moBefore As Double, moThrough As Double, moYear As Double
    Dim deprMethod As String, stopDate As Date
    Dim totExpected As Double, totBooked As Double

    For i = 2 To lastRow
        cost = NumOrZero(wsDep.Cells(i, 5).Value)
        salvage = NumOrZero(wsDep.Cells(i, 6).Value)
        lifeYears = NumOrZero(wsDep.Cells(i, 7).Value)
        deprMethod = UCase(Trim(CStr(wsDep.Cells(i, 8).Value)))
        pyAccum = NumOrZero(wsDep.Cells(i, 9).Value)
        booked = NumOrZero(wsDep.Cells(i, 10).Value)
        leftToTake = cost - salvage - pyAccum
        If leftToTake < 0 Then leftToTake = 0
        expected = 0
        moYear = 0

        If lifeYears > 0 And IsDate(wsDep.Cells(i, 4).Value) Then
            stopDate = yearEnd
            If IsDate(wsDep.Cells(i, 11).Value) Then
                If CDate(wsDep.Cells(i, 11).Value) < stopDate Then stopDate = CDate(wsDep.Cells(i, 11).Value)
            End If
            moBefore = MonthsInUse(wsDep.Cells(i, 4).Value, yearStart - 1, COUNT_FIRST_MONTH)
            moThrough = MonthsInUse(wsDep.Cells(i, 4).Value, stopDate, COUNT_FIRST_MONTH)
            If moThrough > lifeYears * 12 Then moThrough = lifeYears * 12
            moYear = moThrough - moBefore
            If moYear < 0 Then moYear = 0

            If deprMethod = "SL" Then
                expected = (cost - salvage) / (lifeYears * 12) * moYear
            ElseIf deprMethod = "DDB" Then
                ' 200% declining balance on opening book value; no switch to straight-line
                expected = (cost - pyAccum) * 2 / lifeYears * moYear / 12
            End If
            If expected > leftToTake Then expected = leftToTake
            expected = Round(expected, 2)
        End If

        wsAudit.Cells(auditRow, 1).Value = wsDep.Cells(i, 1).Value
        wsAudit.Cells(auditRow, 2).Value = wsDep.Cells(i, 2).Value
        wsAudit.Cells(auditRow, 3).Value = cost
        wsAudit.Cells(auditRow, 4).Value = lifeYears
        wsAudit.Cells(auditRow, 5).Value = deprMethod
        wsAudit.Cells(auditRow, 6).Value = moYear
        wsAudit.Cells(auditRow, 8).Value = booked
        totBooked = totBooked + booked

        If lifeYears > 0 And (deprMethod <> "SL" And deprMethod <> "DDB" Or Not IsDate(wsDep.Cells(i, 4).Value)) Then
            WriteFlag wsAudit.Cells(auditRow, 10), False, "", "RECALC MANUALLY"
        Else
            wsAudit.Cells(auditRow, 7).Value = expected
            wsAudit.Cells(auditRow, 9).Value = booked - expected
            totExpected = totExpected + expected
            If booked > 0 And leftToTake = 0 Then
                WriteFlag wsAudit.Cells(auditRow, 10), False, "", "ALREADY FULLY DEPRECIATED"
            ElseIf lifeYears <= 0 And booked = 0 Then
                wsAudit.Cells(auditRow, 10).Value = "NOT DEPRECIATED"
            Else
                WriteFlag wsAudit.Cells(auditRow, 10), Abs(booked - expected) <= TOLERANCE, "AGREES", "DIFFERENCE"
            End If
        End If
        auditRow = auditRow + 1
    Next i

    wsAudit.Cells(auditRow, 1).Value = "TOTAL"
    wsAudit.Cells(auditRow, 7).Value = totExpected
    wsAudit.Cells(auditRow, 8).Value = totBooked
    wsAudit.Cells(auditRow, 9).Value = totBooked - totExpected
    wsAudit.Range(wsAudit.Cells(auditRow, 1), wsAudit.Cells(auditRow, 10)).Font.Bold = True
    wsAudit.Range(wsAudit.Cells(firstRow, 3), wsAudit.Cells(auditRow, 3)).NumberFormat = "#,##0;(#,##0);-"
    wsAudit.Range(wsAudit.Cells(firstRow, 7), wsAudit.Cells(auditRow, 9)).NumberFormat = "#,##0;(#,##0);-"
    auditRow = auditRow + 3

    ' ========================================
    ' TEST 3: USEFUL-LIFE CONSISTENCY
    ' ========================================
    WriteBar wsAudit, auditRow, "TEST 3: USEFUL-LIFE CONSISTENCY BY CATEGORY", 10
    auditRow = auditRow + 1
    WriteHeads wsAudit, auditRow, Array("Category", "Assets", "Shortest Life", "Longest Life", "Status")
    auditRow = auditRow + 1

    Dim cat As String, seen As Boolean, n As Long
    Dim minLife As Double, maxLife As Double
    For i = 2 To lastRow
        cat = UCase(Trim(CStr(wsDep.Cells(i, 3).Value)))
        seen = False
        For j = 2 To i - 1
            If UCase(Trim(CStr(wsDep.Cells(j, 3).Value))) = cat Then seen = True
        Next j
        If Not seen Then
            n = 0
            For j = i To lastRow
                If UCase(Trim(CStr(wsDep.Cells(j, 3).Value))) = cat Then
                    lifeYears = NumOrZero(wsDep.Cells(j, 7).Value)
                    n = n + 1
                    If n = 1 Then
                        minLife = lifeYears
                        maxLife = lifeYears
                    End If
                    If lifeYears < minLife Then minLife = lifeYears
                    If lifeYears > maxLife Then maxLife = lifeYears
                End If
            Next j
            wsAudit.Cells(auditRow, 1).Value = wsDep.Cells(i, 3).Value
            wsAudit.Cells(auditRow, 2).Value = n
            wsAudit.Cells(auditRow, 3).Value = minLife
            wsAudit.Cells(auditRow, 4).Value = maxLife
            WriteFlag wsAudit.Cells(auditRow, 5), minLife = maxLife, "CONSISTENT", "LIVES DIFFER - COMPARE TO POLICY"
            auditRow = auditRow + 1
        End If
    Next i
    auditRow = auditRow + 2

    ' ========================================
    ' TEST 4: EXPENSE BY MONTH (GL)
    ' ========================================
    WriteBar wsAudit, auditRow, "TEST 4: DEPRECIATION EXPENSE BY MONTH (GL)", 10
    auditRow = auditRow + 1
    WriteHeads wsAudit, auditRow, Array("Month", "Expense", "vs Average", "Status")
    auditRow = auditRow + 1

    Dim avgMonth As Double
    avgMonth = glDepr / 12
    For m = 1 To 12
        wsAudit.Cells(auditRow, 1).Value = DateAdd("m", m - 1, yearStart)
        wsAudit.Cells(auditRow, 1).NumberFormat = "mmm yyyy"
        wsAudit.Cells(auditRow, 2).Value = monthly(m)
        wsAudit.Cells(auditRow, 2).NumberFormat = "#,##0;(#,##0);-"
        If monthly(m) = 0 Then
            WriteFlag wsAudit.Cells(auditRow, 4), False, "", "NO ENTRY"
        ElseIf avgMonth <> 0 Then
            wsAudit.Cells(auditRow, 3).Value = monthly(m) / avgMonth - 1
            wsAudit.Cells(auditRow, 3).NumberFormat = "0.0%"
            WriteFlag wsAudit.Cells(auditRow, 4), Abs(monthly(m) / avgMonth - 1) <= MONTH_SWING, "IN RANGE", "REVIEW"
        End If
        auditRow = auditRow + 1
    Next m
    auditRow = auditRow + 2

    ' ========================================
    ' OPEN MANUAL PROCEDURES
    ' ========================================
    WriteBar wsAudit, auditRow, "MANUAL PROCEDURES STILL OPEN", 10
    auditRow = auditRow + 1
    Dim openItem As Variant
    For Each openItem In Array( _
        "Compare methods, lives, and salvage values to the accounting policy note", _
        "Ask about assets idle, replaced, or retired early", _
        "Trace depreciation charged to inventory or cost of sales, if any", _
        "Agree tax depreciation to the book-tax difference schedule", _
        "CONCLUSION: [Document conclusion]")
        wsAudit.Cells(auditRow, 1).Value = "[  ] " & openItem
        auditRow = auditRow + 1
    Next openItem

    wsAudit.Columns("A").ColumnWidth = 20
    wsAudit.Columns("B").ColumnWidth = 26
    wsAudit.Columns("C:I").ColumnWidth = 15
    wsAudit.Columns("J").ColumnWidth = 30

    Application.ScreenUpdating = True
    MsgBox "Depreciation worksheet created. Review the flags and complete the open procedures.", vbInformation

End Sub

' Months in use from the in-service date through a date
Private Function MonthsInUse(ByVal startDate As Date, ByVal throughDate As Date, ByVal countFirstMonth As Boolean) As Double
    Dim months As Double
    months = (Year(throughDate) - Year(startDate)) * 12 + Month(throughDate) - Month(startDate)
    If countFirstMonth Then months = months + 1
    If months < 0 Then months = 0
    MonthsInUse = months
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

**Limits:** `DDB` here is 200% of the straight-line rate on opening book value, stopping at salvage, with no switch to straight-line. An asset placed in service this year is prorated by month. Half-year and mid-quarter conventions, units of production, and assets whose life was changed need a manual recalculation.

---

## Test It First: Sample Data and Expected Result

Enter these rows, change the date line to `yearEnd = DateSerial(2025, 12, 31)`, run the macro, and compare your output with the tables below. The data is made up, with planted errors. For the amortization line, also add the `Intangibles_Schedule` from the [Intangible Assets page](../balance-sheet/intangibles.md#test-it-first-sample-data-and-expected-result).

**`Depreciation_Schedule`** (headers in row 1)

| Asset_ID | Description | Category | In_Service_Date | Cost | Salvage | Useful_Life | Method | PY_Accum_Depr | CY_Depreciation | Disposal_Date |
|---|---|---|---|---|---|---|---|---|---|---|
| FA-001 | Building - HQ | Buildings | 03/15/2018 | 2500000 | 0 | 39 | SL | 432692 | 64103 |  |
| FA-002 | Land - HQ | Land | 03/15/2018 | 400000 | 0 |  | N/A | 0 | 0 |  |
| FA-005 | Forklift | Machinery | 05/01/2016 | 42000 | 0 | 7 | SL | 42000 | 6000 |  |
| FA-010 | Delivery truck | Vehicles | 01/10/2021 | 125000 | 5000 | 5 | SL | 94000 | 24000 |  |
| FA-012 | Hydraulic press | Machinery | 12/15/2023 | 100000 | 0 | 7 | DDB | 28571 | 20408 |  |
| FA-018 | Computer systems | Computers | 12/20/2021 | 85000 | 0 | 5 | SL | 51000 | 14000 |  |
| FA-030 | CNC machine | Machinery | 06/25/2025 | 210000 | 0 | 7 | SL | 0 | 15000 |  |
| FA-031 | Laptops | Computers | 09/12/2025 | 36000 | 0 | 3 | SL | 0 | 3000 |  |

**`GL_Detail`** (headers in row 1)

| Date | JE_Number | Account | Account_Name | Description | Debit | Credit | Source |
|---|---|---|---|---|---|---|---|
| 01/31/2025 | JE-D01 | 6700 | Depreciation Expense | Monthly depreciation | 10700 |  | FA |
| 02/28/2025 | JE-D02 | 6700 | Depreciation Expense | Monthly depreciation | 10700 |  | FA |
| 03/31/2025 | JE-D03 | 6700 | Depreciation Expense | Monthly depreciation | 10700 |  | FA |
| 04/30/2025 | JE-D04 | 6700 | Depreciation Expense | Monthly depreciation | 10700 |  | FA |
| 05/31/2025 | JE-D05 | 6700 | Depreciation Expense | Monthly depreciation | 10700 |  | FA |
| 06/30/2025 | JE-D06 | 6700 | Depreciation Expense | Monthly depreciation | 10700 |  | FA |
| 07/31/2025 | JE-D07 | 6700 | Depreciation Expense | Monthly depreciation | 13200 |  | FA |
| 09/30/2025 | JE-D09 | 6700 | Depreciation Expense | Monthly depreciation | 26400 |  | FA |
| 10/31/2025 | JE-D10 | 6700 | Depreciation Expense | Monthly depreciation | 14200 |  | FA |
| 11/30/2025 | JE-D11 | 6700 | Depreciation Expense | Monthly depreciation | 14200 |  | FA |
| 12/31/2025 | JE-D12 | 6700 | Depreciation Expense | Monthly depreciation | 14311 |  | FA |
| 12/31/2025 | JE-1231 | 6750 | Amortization Expense | 2025 amortization | 118000 |  | GL |

> **Before relying on this output:** a "RECONCILED", "AGREES" or "WITHIN TOLERANCE" flag means only that two inputs agreed. It is not audit evidence that the inputs are right, and it does not replace the manual procedures listed as open. The macro was run on this test data in LibreOffice's VBA-compatible mode, not in Excel; run the same check in your copy of Excel first.

**TEST 1: EXPENSE TIE-OUT**

| Expense | Per GL | Per Schedule | Difference | Status |
|---|---|---|---|---|
| Depreciation | 146,511 | 146,511 | - | RECONCILED |
| Amortization | 118,000 | 118,000 | - | RECONCILED |

**TEST 2: RECALCULATION BY ASSET**

| Asset ID | Description | Cost | Life (Yrs) | Method | Mo in Year | Expected | Per Schedule | Difference | Status |
|---|---|---|---|---|---|---|---|---|---|
| FA-001 | Building - HQ | 2,500,000 | 39 | SL | 12 | 64,103 | 64,103 | 0 | AGREES |
| FA-002 | Land - HQ | 400,000 | 0 | N/A | 0 | - | - | - | NOT DEPRECIATED |
| FA-005 | Forklift | 42,000 | 7 | SL | 0 | - | 6,000 | 6,000 | ALREADY FULLY DEPRECIATED |
| FA-010 | Delivery truck | 125,000 | 5 | SL | 12 | 24,000 | 24,000 | - | AGREES |
| FA-012 | Hydraulic press | 100,000 | 7 | DDB | 12 | 20,408 | 20,408 | (0) | AGREES |
| FA-018 | Computer systems | 85,000 | 5 | SL | 12 | 17,000 | 14,000 | (3,000) | DIFFERENCE |
| FA-030 | CNC machine | 210,000 | 7 | SL | 6 | 15,000 | 15,000 | - | AGREES |
| FA-031 | Laptops | 36,000 | 3 | SL | 3 | 3,000 | 3,000 | - | AGREES |
| TOTAL |  |  |  |  |  | 143,511 | 146,511 | 3,000 |  |

What the exceptions mean:
- **FA-005:** already fully depreciated ($42,000 of $42,000), yet $6,000 more was expensed. Proposed entry: debit accumulated depreciation, credit depreciation expense, $6,000.
- **FA-018:** $85,000 / 5 years = $17,000. The schedule is $3,000 short.
- **Net effect:** expense is overstated by $3,000. The two errors partly offset, and Test 1 shows none of it because the GL and the schedule agree with each other.

**TEST 3: USEFUL-LIFE CONSISTENCY**

| Category | Assets | Shortest Life | Longest Life | Status |
|---|---|---|---|---|
| Buildings | 1 | 39 | 39 | CONSISTENT |
| Land | 1 | 0 | 0 | CONSISTENT |
| Machinery | 3 | 7 | 7 | CONSISTENT |
| Vehicles | 1 | 5 | 5 | CONSISTENT |
| Computers | 2 | 3 | 5 | LIVES DIFFER - COMPARE TO POLICY |

**TEST 4: DEPRECIATION EXPENSE BY MONTH (GL)**

| Month | Expense | vs Average | Status |
|---|---|---|---|
| Jan 2025 | 10,700 | -12.4% | IN RANGE |
| Feb 2025 | 10,700 | -12.4% | IN RANGE |
| Mar 2025 | 10,700 | -12.4% | IN RANGE |
| Apr 2025 | 10,700 | -12.4% | IN RANGE |
| May 2025 | 10,700 | -12.4% | IN RANGE |
| Jun 2025 | 10,700 | -12.4% | IN RANGE |
| Jul 2025 | 13,200 | 8.1% | IN RANGE |
| Aug 2025 | - |  | NO ENTRY |
| Sep 2025 | 26,400 | 116.2% | REVIEW |
| Oct 2025 | 14,200 | 16.3% | IN RANGE |
| Nov 2025 | 14,200 | 16.3% | IN RANGE |
| Dec 2025 | 14,311 | 17.2% | IN RANGE |

August has no entry and September is about double: the August entry was probably posted in September. The year is right, but interim statements would have been wrong.

---

## Key Audit Considerations

| Consideration | Audit Response |
|--------------|----------------|
| **Changed life or salvage value** | Change in estimate: applied prospectively, no restatement (ASC 250-10-45-17). Ask what new information supports it |
| **Changed method** | Treated as a change in estimate effected by a change in principle (ASC 250-10-45-18); needs justification and disclosure |
| **Idle assets** | Ask why they are idle; consider the impairment indicators on the [PP&E page](../balance-sheet/ppe.md) |
| **Production assets** | Depreciation on manufacturing assets belongs in inventory cost and cost of sales, so it may not all be in 67xx |
| **Fully depreciated assets still in use** | A long list suggests that lives are too short |
| **Leasehold improvements** | Generally the shorter of useful life or lease term (ASC 842-20-35-12) |
| **Book vs. tax** | Bonus depreciation and Section 179 create temporary differences; trace them to the [Income Tax page](./income-tax.md) |

---

[⬅️ Back to FS Auditing](../README.md) | [⬅️ Payroll](./payroll.md) | [➡️ Interest Expense](./interest.md)
