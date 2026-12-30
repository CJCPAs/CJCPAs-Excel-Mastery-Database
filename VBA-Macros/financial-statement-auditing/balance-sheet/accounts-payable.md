# Accounts Payable Audit VBA

*Educational only, provided "as is." Not professional advice. Back up your file before you run a macro. See the [full disclaimer](../../../README.md#important-disclaimer).*

> **AP Audit - Search for Unrecorded Liabilities** - VBA starting points for auditing payables per GAAS/GAAP

---

## Account Overview

| Item | Description |
|------|-------------|
| **GL Accounts** | 2000-2099 (typically) |
| **Assertions** | **Completeness** (primary), Existence, Accuracy, Cutoff |
| **Risk Level** | HIGH (understatement risk) |
| **Key Documents** | AP aging, vendor invoices, subsequent disbursements, statements |

**Key Audit Focus:** Unlike AR, AP risk is primarily **understatement** (completeness) - companies may not record all liabilities.

---

## Required Inputs

### Input Sheet 1: `GL_Detail`
General ledger detail for AP accounts

| Column | Header | Example |
|--------|--------|---------|
| A | `Date` | 12/31/2024 |
| B | `JE_Number` | JE-2024-5678 |
| C | `Account` | 2000 |
| D | `Account_Name` | Accounts Payable |
| E | `Description` | Vendor invoice |
| F | `Debit` | 0 |
| G | `Credit` | 15000 |
| H | `Source` | AP |

`GL_Detail` needs an opening-balance line (or all activity since inception) for the balance to tie.

### Input Sheet 2: `AP_Aging`
Accounts payable aging report

| Column | Header | Example |
|--------|--------|---------|
| A | `Vendor_ID` | VEND001 |
| B | `Vendor_Name` | ABC Supplies |
| C | `Invoice_Number` | INV-9876 |
| D | `Invoice_Date` | 12/15/2024 |
| E | `Due_Date` | 01/15/2025 |
| F | `Amount` | 15000 |
| G | `Current` | 15000 |
| H | `1_30_Days` | 0 |
| I | `31_60_Days` | 0 |
| J | `Over_60_Days` | 0 |

### Input Sheet 3: `Subsequent_Disbursements`
Cash disbursements after year-end

| Column | Header | Example |
|--------|--------|---------|
| A | `Check_Date` | 01/10/2025 |
| B | `Check_Number` | 5001 |
| C | `Vendor_ID` | VEND001 |
| D | `Vendor_Name` | ABC Supplies |
| E | `Invoice_Number` | INV-9876 |
| F | `Invoice_Date` | 12/15/2024 |
| G | `Amount` | 15000 |

---

## Audit Procedures

### 1. Complete AP Audit Module

```vba
Sub AuditAccountsPayable()
    '================================================
    ' ACCOUNTS PAYABLE - COMPLETE AUDIT MODULE
    '
    ' INPUTS REQUIRED:
    '   - Sheet "GL_Detail" with AP transactions
    '   - Sheet "AP_Aging" with aged payables
    '   - Sheet "Subsequent_Disbursements" with post Y/E payments
    '
    ' OUTPUTS:
    '   - Creates "AP_Audit" worksheet with all test results
    '   - Performs search for unrecorded liabilities
    '   - Cutoff is a separate macro: TestPurchaseCutoff
    '   - Analyzes vendor concentrations
    '
    ' ASSERTIONS TESTED:
    '   - COMPLETENESS (primary - unrecorded liabilities)
    '   - Existence (vendor confirmation - manual)
    '   - Accuracy (invoice agreement - manual)
    '   - Cutoff (goods/services received)
    '================================================

    ' PERIOD END - SET THIS for each engagement (default: last completed calendar year-end)
    Dim yearEnd As Date
    yearEnd = DateSerial(Year(Date) - 1, 12, 31)

    Dim wsGL As Worksheet
    Dim wsAP As Worksheet
    Dim wsDisb As Worksheet
    Dim wsAudit As Worksheet
    Dim lastRow As Long, i As Long
    Dim auditRow As Long

    ' Materiality thresholds
    Const MATERIALITY As Double = 50000
    Const TRIVIAL As Double = 2500
    Const SEARCH_THRESHOLD As Double = 5000  ' Search for items over this

    ' Validate required sheets
    On Error Resume Next
    Set wsGL = ThisWorkbook.Sheets("GL_Detail")
    Set wsAP = ThisWorkbook.Sheets("AP_Aging")
    Set wsDisb = ThisWorkbook.Sheets("Subsequent_Disbursements")
    On Error GoTo 0

    If wsGL Is Nothing Or wsAP Is Nothing Then
        MsgBox "Required sheets not found." & vbCrLf & _
               "Please ensure GL_Detail and AP_Aging sheets exist.", vbCritical
        Exit Sub
    End If

    ' Create audit worksheet
    ' Excel asks before deleting a prior copy (any notes typed on it are lost). Cancel keeps it and stops the macro.
    On Error Resume Next
    ThisWorkbook.Sheets("AP_Audit").Delete
    Set wsAudit = ThisWorkbook.Sheets("AP_Audit")
    On Error GoTo 0
    If Not wsAudit Is Nothing Then Exit Sub

    Set wsAudit = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
    wsAudit.Name = "AP_Audit"

    Application.ScreenUpdating = False

    ' ========================================
    ' HEADER
    ' ========================================
    With wsAudit
        .Range("A1").Value = "ACCOUNTS PAYABLE - AUDIT WORKPAPER"
        .Range("A1").Font.Bold = True
        .Range("A1").Font.Size = 14

        .Range("A2").Value = "Period: " & Format(yearEnd, "mmmm d, yyyy")
        .Range("A3").Value = "Prepared: " & Environ("USERNAME") & " on " & Now
        .Range("A4").Value = "Materiality: " & Format(MATERIALITY, "$#,##0")

        auditRow = 6
    End With

    ' ========================================
    ' TEST 1: GL TO SUB-LEDGER RECONCILIATION
    ' ========================================
    With wsAudit
        .Cells(auditRow, 1).Value = "TEST 1: GL TO SUB-LEDGER RECONCILIATION"
        .Cells(auditRow, 1).Font.Bold = True
        .Cells(auditRow, 1).Interior.Color = RGB(0, 51, 102)
        .Cells(auditRow, 1).Font.Color = RGB(255, 255, 255)
        .Range(.Cells(auditRow, 1), .Cells(auditRow, 5)).Merge
        auditRow = auditRow + 2

        ' Calculate GL Balance (credit balance = positive)
        Dim glBalance As Double
        glBalance = 0
        lastRow = wsGL.Cells(wsGL.Rows.Count, "A").End(xlUp).Row

        For i = 2 To lastRow
            If Left(wsGL.Cells(i, 3).Value, 2) = "20" And _
               OnOrBeforePeriodEnd(wsGL.Cells(i, 1).Value, yearEnd) Then  ' AP accounts
                glBalance = glBalance + wsGL.Cells(i, 7).Value - wsGL.Cells(i, 6).Value
            End If
        Next i

        ' Calculate Sub-ledger Balance
        Dim subBalance As Double
        subBalance = 0
        lastRow = wsAP.Cells(wsAP.Rows.Count, "A").End(xlUp).Row

        For i = 2 To lastRow
            subBalance = subBalance + wsAP.Cells(i, 6).Value
        Next i

        If subBalance = 0 Then
            Application.ScreenUpdating = True
            MsgBox "AP_Aging column F totals zero. Check the sub-ledger.", vbCritical
            Exit Sub
        End If

        Dim reconDiff As Double
        reconDiff = glBalance - subBalance

        .Cells(auditRow, 1).Value = "GL Balance (2000-2099):"
        .Cells(auditRow, 2).Value = glBalance
        auditRow = auditRow + 1

        .Cells(auditRow, 1).Value = "Sub-Ledger Balance:"
        .Cells(auditRow, 2).Value = subBalance
        auditRow = auditRow + 1

        .Cells(auditRow, 1).Value = "DIFFERENCE:"
        .Cells(auditRow, 1).Font.Bold = True
        .Cells(auditRow, 2).Value = reconDiff

        If Abs(reconDiff) < 1 Then
            .Cells(auditRow, 3).Value = "RECONCILED"
            .Cells(auditRow, 3).Interior.Color = RGB(198, 239, 206)
        ElseIf Abs(reconDiff) < TRIVIAL Then
            .Cells(auditRow, 3).Value = "TRIVIAL DIFF"
            .Cells(auditRow, 3).Interior.Color = RGB(255, 235, 156)
        Else
            .Cells(auditRow, 3).Value = "EXCEPTION"
            .Cells(auditRow, 3).Interior.Color = RGB(255, 199, 206)
        End If

        .Range(.Cells(auditRow - 2, 2), .Cells(auditRow, 2)).NumberFormat = "_($* #,##0.00_);_($* (#,##0.00);_($* ""-""??_);_(@_)"
        auditRow = auditRow + 3
    End With

    ' ========================================
    ' TEST 2: SEARCH FOR UNRECORDED LIABILITIES
    ' ========================================
    If Not wsDisb Is Nothing Then
        With wsAudit
            .Cells(auditRow, 1).Value = "TEST 2: SEARCH FOR UNRECORDED LIABILITIES"
            .Cells(auditRow, 1).Font.Bold = True
            .Cells(auditRow, 1).Interior.Color = RGB(0, 51, 102)
            .Cells(auditRow, 1).Font.Color = RGB(255, 255, 255)
            .Range(.Cells(auditRow, 1), .Cells(auditRow, 8)).Merge
            auditRow = auditRow + 1

            .Cells(auditRow, 1).Value = "Examining subsequent disbursements for items that should have been accrued at Y/E"
            auditRow = auditRow + 2

            .Cells(auditRow, 1).Value = "Check Date"
            .Cells(auditRow, 2).Value = "Check #"
            .Cells(auditRow, 3).Value = "Vendor"
            .Cells(auditRow, 4).Value = "Invoice #"
            .Cells(auditRow, 5).Value = "Invoice Date"
            .Cells(auditRow, 6).Value = "Amount"
            .Cells(auditRow, 7).Value = "In Y/E AP?"
            .Cells(auditRow, 8).Value = "Status"
            .Range(.Cells(auditRow, 1), .Cells(auditRow, 8)).Font.Bold = True
            auditRow = auditRow + 1

            Dim searchStart As Long
            searchStart = auditRow

            Dim unrecordedCount As Long
            Dim unrecordedAmount As Double

            lastRow = wsDisb.Cells(wsDisb.Rows.Count, "A").End(xlUp).Row
            Dim apLastRow As Long
            apLastRow = wsAP.Cells(wsAP.Rows.Count, "A").End(xlUp).Row

            For i = 2 To lastRow
                Dim disbAmt As Double
                Dim invDate As Date
                Dim invNum As String
                Dim vendorName As String
                Dim foundInAP As Boolean

                disbAmt = wsDisb.Cells(i, 7).Value

                ' Only test items over search threshold
                If disbAmt >= SEARCH_THRESHOLD Then
                    invNum = wsDisb.Cells(i, 5).Value
                    vendorName = wsDisb.Cells(i, 4).Value

                    If IsDate(wsDisb.Cells(i, 6).Value) Then
                        invDate = wsDisb.Cells(i, 6).Value
                    Else
                        invDate = yearEnd  ' No valid date: treat as potentially unrecorded, not as OK
                    End If

                    ' Check if invoice was in Y/E AP (same vendor AND invoice number)
                    foundInAP = False
                    Dim j As Long
                    For j = 2 To apLastRow
                        If CStr(wsAP.Cells(j, 3).Value) = invNum And _
                           CStr(wsAP.Cells(j, 1).Value) = CStr(wsDisb.Cells(i, 3).Value) Then
                            foundInAP = True
                            Exit For
                        End If
                    Next j

                    .Cells(auditRow, 1).Value = wsDisb.Cells(i, 1).Value
                    .Cells(auditRow, 2).Value = wsDisb.Cells(i, 2).Value
                    .Cells(auditRow, 3).Value = vendorName
                    .Cells(auditRow, 4).Value = invNum
                    .Cells(auditRow, 5).Value = wsDisb.Cells(i, 6).Value
                    .Cells(auditRow, 6).Value = disbAmt

                    If foundInAP Then
                        .Cells(auditRow, 7).Value = "Yes"
                        .Cells(auditRow, 8).Value = "In Y/E AP"
                        .Cells(auditRow, 8).Interior.Color = RGB(198, 239, 206)
                    Else
                        ' Invoice dated before Y/E but not in AP?
                        If invDate <= yearEnd Then
                            .Cells(auditRow, 7).Value = "NO"
                            .Cells(auditRow, 8).Value = "POSSIBLE UNRECORDED - CHECK ACCRUALS"
                            .Cells(auditRow, 8).Interior.Color = RGB(255, 199, 206)
                            unrecordedCount = unrecordedCount + 1
                            unrecordedAmount = unrecordedAmount + disbAmt
                        Else
                            .Cells(auditRow, 7).Value = "N/A"
                            .Cells(auditRow, 8).Value = "Post-Y/E invoice - CHECK RECEIPT DATE"
                            ' Goods or services received before Y/E but invoiced after are a common unrecorded liability
                            .Cells(auditRow, 8).Interior.Color = RGB(255, 235, 156)
                        End If
                    End If

                    auditRow = auditRow + 1
                End If
            Next i

            ' Format
            .Range(.Cells(searchStart, 6), .Cells(auditRow - 1, 6)).NumberFormat = "_($* #,##0.00_);_($* (#,##0.00);_($* ""-""??_);_(@_)"
            .Range(.Cells(searchStart, 1), .Cells(auditRow - 1, 1)).NumberFormat = "mm/dd/yyyy"
            .Range(.Cells(searchStart, 5), .Cells(auditRow - 1, 5)).NumberFormat = "mm/dd/yyyy"

            ' Summary
            auditRow = auditRow + 1
            .Cells(auditRow, 1).Value = "POSSIBLE UNRECORDED LIABILITIES (before checking accruals and receipt dates):"
            .Cells(auditRow, 1).Font.Bold = True
            auditRow = auditRow + 1

            .Cells(auditRow, 1).Value = "Count:"
            .Cells(auditRow, 2).Value = unrecordedCount
            auditRow = auditRow + 1

            .Cells(auditRow, 1).Value = "Total Amount:"
            .Cells(auditRow, 2).Value = unrecordedAmount
            .Cells(auditRow, 2).NumberFormat = "_($* #,##0.00_);_($* (#,##0.00);_($* ""-""??_);_(@_)"

            If unrecordedAmount >= MATERIALITY Then
                .Cells(auditRow, 3).Value = "MATERIAL - INVESTIGATE, PROPOSE ADJUSTMENT"
                .Cells(auditRow, 3).Interior.Color = RGB(255, 199, 206)
            ElseIf unrecordedAmount >= TRIVIAL Then
                .Cells(auditRow, 3).Value = "Above trivial - document"
                .Cells(auditRow, 3).Interior.Color = RGB(255, 235, 156)
            End If

            auditRow = auditRow + 3
        End With
    End If

    ' ========================================
    ' TEST 3: VENDOR CONCENTRATION ANALYSIS
    ' ========================================
    With wsAudit
        .Cells(auditRow, 1).Value = "TEST 3: VENDOR CONCENTRATION ANALYSIS"
        .Cells(auditRow, 1).Font.Bold = True
        .Cells(auditRow, 1).Interior.Color = RGB(0, 51, 102)
        .Cells(auditRow, 1).Font.Color = RGB(255, 255, 255)
        .Range(.Cells(auditRow, 1), .Cells(auditRow, 5)).Merge
        auditRow = auditRow + 2

        .Cells(auditRow, 1).Value = "Vendor"
        .Cells(auditRow, 2).Value = "Balance"
        .Cells(auditRow, 3).Value = "% of Total AP"
        .Cells(auditRow, 4).Value = "Risk Level"
        .Range(.Cells(auditRow, 1), .Cells(auditRow, 4)).Font.Bold = True
        auditRow = auditRow + 1

        Dim concStart As Long
        concStart = auditRow

        ' Aggregate by vendor
        Dim vendDict As Object
        Set vendDict = CreateObject("Scripting.Dictionary")

        lastRow = wsAP.Cells(wsAP.Rows.Count, "A").End(xlUp).Row

        For i = 2 To lastRow
            Dim vendID As String
            Dim vendName As String
            Dim vendAmt As Double

            vendID = wsAP.Cells(i, 1).Value
            vendName = wsAP.Cells(i, 2).Value
            vendAmt = wsAP.Cells(i, 6).Value

            If vendDict.Exists(vendID) Then
                vendDict(vendID) = Array(vendName, vendDict(vendID)(1) + vendAmt)
            Else
                vendDict.Add vendID, Array(vendName, vendAmt)
            End If
        Next i

        ' Output top vendors
        Dim key As Variant
        Dim vendData As Variant

        For Each key In vendDict.Keys
            vendData = vendDict(key)

            If vendData(1) >= SEARCH_THRESHOLD Then
                .Cells(auditRow, 1).Value = vendData(0)
                .Cells(auditRow, 2).Value = vendData(1)
                .Cells(auditRow, 3).Value = vendData(1) / subBalance

                If vendData(1) / subBalance > 0.25 Then
                    .Cells(auditRow, 4).Value = "HIGH CONCENTRATION"
                    .Cells(auditRow, 4).Interior.Color = RGB(255, 199, 206)
                ElseIf vendData(1) / subBalance > 0.1 Then
                    .Cells(auditRow, 4).Value = "Moderate"
                    .Cells(auditRow, 4).Interior.Color = RGB(255, 235, 156)
                Else
                    .Cells(auditRow, 4).Value = "Normal"
                End If

                auditRow = auditRow + 1
            End If
        Next key

        .Range(.Cells(concStart, 2), .Cells(auditRow - 1, 2)).NumberFormat = "_($* #,##0_);_($* (#,##0);_($* ""-""??_);_(@_)"
        .Range(.Cells(concStart, 3), .Cells(auditRow - 1, 3)).NumberFormat = "0.0%"

        auditRow = auditRow + 3
    End With

    ' ========================================
    ' TEST 4: AP AGING ANALYSIS
    ' ========================================
    With wsAudit
        .Cells(auditRow, 1).Value = "TEST 4: AGING ANALYSIS"
        .Cells(auditRow, 1).Font.Bold = True
        .Cells(auditRow, 1).Interior.Color = RGB(0, 51, 102)
        .Cells(auditRow, 1).Font.Color = RGB(255, 255, 255)
        .Range(.Cells(auditRow, 1), .Cells(auditRow, 4)).Merge
        auditRow = auditRow + 2

        ' Sum aging buckets
        Dim bucketCurrent As Double, bucket30 As Double
        Dim bucket60 As Double, bucketOver60 As Double

        lastRow = wsAP.Cells(wsAP.Rows.Count, "A").End(xlUp).Row

        For i = 2 To lastRow
            bucketCurrent = bucketCurrent + Val(wsAP.Cells(i, 7).Value)
            bucket30 = bucket30 + Val(wsAP.Cells(i, 8).Value)
            bucket60 = bucket60 + Val(wsAP.Cells(i, 9).Value)
            bucketOver60 = bucketOver60 + Val(wsAP.Cells(i, 10).Value)
        Next i

        .Cells(auditRow, 1).Value = "Current:"
        .Cells(auditRow, 2).Value = bucketCurrent
        .Cells(auditRow, 3).Value = bucketCurrent / subBalance
        auditRow = auditRow + 1

        .Cells(auditRow, 1).Value = "1-30 Days:"
        .Cells(auditRow, 2).Value = bucket30
        .Cells(auditRow, 3).Value = bucket30 / subBalance
        auditRow = auditRow + 1

        .Cells(auditRow, 1).Value = "31-60 Days:"
        .Cells(auditRow, 2).Value = bucket60
        .Cells(auditRow, 3).Value = bucket60 / subBalance
        auditRow = auditRow + 1

        .Cells(auditRow, 1).Value = "Over 60 Days:"
        .Cells(auditRow, 2).Value = bucketOver60
        .Cells(auditRow, 3).Value = bucketOver60 / subBalance

        If bucketOver60 / subBalance > 0.1 Then
            .Cells(auditRow, 4).Value = "HIGH - INVESTIGATE"
            .Cells(auditRow, 4).Interior.Color = RGB(255, 199, 206)
        End If

        .Range(.Cells(auditRow - 3, 2), .Cells(auditRow, 2)).NumberFormat = "_($* #,##0_);_($* (#,##0);_($* ""-""??_);_(@_)"
        .Range(.Cells(auditRow - 3, 3), .Cells(auditRow, 3)).NumberFormat = "0.0%"

        auditRow = auditRow + 3
    End With

    ' ========================================
    ' AUDIT SUMMARY
    ' ========================================
    With wsAudit
        .Cells(auditRow, 1).Value = "AUDIT SUMMARY"
        .Cells(auditRow, 1).Font.Bold = True
        .Cells(auditRow, 1).Interior.Color = RGB(0, 51, 102)
        .Cells(auditRow, 1).Font.Color = RGB(255, 255, 255)
        .Range(.Cells(auditRow, 1), .Cells(auditRow, 4)).Merge
        auditRow = auditRow + 2

        .Cells(auditRow, 1).Value = "Total AP Balance:"
        .Cells(auditRow, 2).Value = subBalance
        .Cells(auditRow, 2).NumberFormat = "_($* #,##0_);_($* (#,##0);_($* ""-""??_);_(@_)"
        auditRow = auditRow + 2

        .Cells(auditRow, 1).Value = "Procedures Performed:"
        auditRow = auditRow + 1

        .Cells(auditRow, 1).Value = "  " & ChrW(10003) & " GL to sub-ledger reconciliation"
        auditRow = auditRow + 1
        .Cells(auditRow, 1).Value = "  " & IIf(wsDisb Is Nothing, ChrW(9744), ChrW(10003)) & " Search for unrecorded liabilities"
        auditRow = auditRow + 1
        .Cells(auditRow, 1).Value = "  " & ChrW(10003) & " Vendor concentration analysis"
        auditRow = auditRow + 1
        .Cells(auditRow, 1).Value = "  " & ChrW(10003) & " Aging analysis"
        auditRow = auditRow + 1
        .Cells(auditRow, 1).Value = "  " & ChrW(9744) & " Vendor confirmations (manual)"
        auditRow = auditRow + 1
        .Cells(auditRow, 1).Value = "  " & ChrW(9744) & " Cutoff testing (manual)"
        auditRow = auditRow + 2

        .Cells(auditRow, 1).Value = "CONCLUSION:"
        .Cells(auditRow, 1).Font.Bold = True
        auditRow = auditRow + 1
        .Cells(auditRow, 1).Value = "[Document conclusion based on procedures performed]"
        .Cells(auditRow, 1).Font.Italic = True

        ' Column widths
        .Columns("A").ColumnWidth = 30
        .Columns("B:H").ColumnWidth = 15

    End With

    Application.ScreenUpdating = True

    MsgBox "Accounts Payable Audit Complete!" & vbCrLf & vbCrLf & _
           "Total AP: " & Format(subBalance, "$#,##0") & vbCrLf & _
           "Review the AP_Audit worksheet.", vbInformation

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

### 2. Purchase Cutoff Testing

```vba
Sub TestPurchaseCutoff()
    '================================================
    ' Purchase Cutoff Testing
    ' Tests purchases/receipts around year-end
    '================================================

    ' PERIOD END - SET THIS for each engagement (default: last completed calendar year-end)
    Dim yearEnd As Date
    yearEnd = DateSerial(Year(Date) - 1, 12, 31)

    Dim wsGL As Worksheet
    Dim wsCutoff As Worksheet
    Dim lastRow As Long
    Dim i As Long
    Dim cutoffRow As Long

    Const CUTOFF_DAYS As Long = 5

    On Error Resume Next
    Set wsGL = ThisWorkbook.Sheets("GL_Detail")
    On Error GoTo 0

    If wsGL Is Nothing Then
        MsgBox "GL_Detail sheet required.", vbExclamation
        Exit Sub
    End If

    ' Create cutoff worksheet
    ' Excel asks before deleting a prior copy (any notes typed on it are lost). Cancel keeps it and stops the macro.
    On Error Resume Next
    ThisWorkbook.Sheets("Purchase_Cutoff").Delete
    Set wsCutoff = ThisWorkbook.Sheets("Purchase_Cutoff")
    On Error GoTo 0
    If Not wsCutoff Is Nothing Then Exit Sub

    Set wsCutoff = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
    wsCutoff.Name = "Purchase_Cutoff"

    Application.ScreenUpdating = False

    With wsCutoff
        .Range("A1").Value = "PURCHASE CUTOFF TESTING"
        .Range("A1").Font.Bold = True
        .Range("A1").Font.Size = 14

        .Range("A2").Value = "Testing transactions within " & CUTOFF_DAYS & " days of year-end"

        .Range("A4").Value = "Date"
        .Range("B4").Value = "JE Number"
        .Range("C4").Value = "Account"
        .Range("D4").Value = "Description"
        .Range("E4").Value = "Amount"
        .Range("F4").Value = "Days from Y/E"
        .Range("G4").Value = "Receipt Date"
        .Range("H4").Value = "Cutoff Status"
        .Range("A4:H4").Font.Bold = True
        .Range("A4:H4").Interior.Color = RGB(0, 51, 102)
        .Range("A4:H4").Font.Color = RGB(255, 255, 255)

        cutoffRow = 5

        lastRow = wsGL.Cells(wsGL.Rows.Count, "A").End(xlUp).Row

        For i = 2 To lastRow
            ' Filter for AP accounts (2000s) and expense accounts (5000-7000s)
            If Left(wsGL.Cells(i, 3).Value, 1) = "2" Or _
               (Val(Left(wsGL.Cells(i, 3).Value, 1)) >= 5 And Val(Left(wsGL.Cells(i, 3).Value, 1)) <= 7) Then

                If IsDate(wsGL.Cells(i, 1).Value) Then
                    Dim transDate As Date
                    Dim daysFromYE As Long

                    transDate = wsGL.Cells(i, 1).Value
                    daysFromYE = transDate - yearEnd

                    If Abs(daysFromYE) <= CUTOFF_DAYS Then
                        .Cells(cutoffRow, 1).Value = transDate
                        .Cells(cutoffRow, 2).Value = wsGL.Cells(i, 2).Value
                        .Cells(cutoffRow, 3).Value = wsGL.Cells(i, 3).Value
                        .Cells(cutoffRow, 4).Value = wsGL.Cells(i, 5).Value
                        .Cells(cutoffRow, 5).Value = wsGL.Cells(i, 7).Value - wsGL.Cells(i, 6).Value
                        .Cells(cutoffRow, 6).Value = daysFromYE

                        If daysFromYE > 0 Then
                            .Cells(cutoffRow, 8).Value = "AFTER Y/E - VERIFY RECEIPT"
                            .Cells(cutoffRow, 8).Interior.Color = RGB(255, 199, 206)
                        Else
                            .Cells(cutoffRow, 8).Value = "Before Y/E"
                            .Cells(cutoffRow, 8).Interior.Color = RGB(198, 239, 206)
                        End If

                        cutoffRow = cutoffRow + 1
                    End If
                End If
            End If
        Next i

        ' Format
        .Columns("A").ColumnWidth = 12
        .Columns("B:H").ColumnWidth = 15
        .Range("E:E").NumberFormat = "_($* #,##0.00_);_($* (#,##0.00);_($* ""-""??_);_(@_)"

    End With

    Application.ScreenUpdating = True

    MsgBox "Purchase cutoff testing complete!", vbInformation

End Sub
```

---

## Output Examples

> **Before relying on this output:** the layouts below are simplified illustrations with made-up data; the macro's own column headings and wording differ in places. A "PASS", "OK" or "RECONCILED" flag means only that two inputs agreed. It is not audit evidence that the inputs are right, and it does not replace the manual procedures listed as open.

### Generated `AP_Audit` Worksheet

**TEST 1: GL TO SUB-LEDGER RECONCILIATION**
```
┌─────────────────────────────────────────────────────────────────────────────────────┐
│ ACCOUNTS PAYABLE - AUDIT WORKPAPER                                                  │
│ Period: 12/31/2024                                                                  │
│ Materiality: $50,000                                                                │
├─────────────────────────────────────────────────────────────────────────────────────┤
│ TEST 1: GL TO SUB-LEDGER RECONCILIATION                                             │
├────────────────────────────────┬────────────────┬────────────────┬──────────────────┤
│ Description                    │ Amount         │ Reference      │ Status           │
├────────────────────────────────┼────────────────┼────────────────┼──────────────────┤
│ GL Balance - Accounts 2000-2099│ $687,450       │ TB             │                  │
│ AP Aging Sub-Ledger Total      │ $687,450       │ Aging Report   │                  │
│ Difference                     │ $0.00          │                │ ✓ RECONCILED     │
└────────────────────────────────┴────────────────┴────────────────┴──────────────────┘
```

**TEST 2: SEARCH FOR UNRECORDED LIABILITIES**
```
┌──────────────────────────────────────────────────────────────────────────────────────────────────────┐
│ TEST 2: SEARCH FOR UNRECORDED LIABILITIES                                                            │
│ Testing subsequent disbursements from 01/01/2025 to 01/31/2025                                       │
├────────────┬───────────┬─────────────────────────┬────────────┬────────────┬────────────┬────────────┤
│ Check Date │ Check #   │ Vendor                  │ Amount     │ Inv Date   │ Goods Rec  │ Status     │
├────────────┼───────────┼─────────────────────────┼────────────┼────────────┼────────────┼────────────┤
│ 01/05/2025 │ 8901      │ ABC Supplies Inc        │ $12,500    │ 12/28/2024 │ 12/30/2024 │ ✓ Recorded │
│ 01/08/2025 │ 8905      │ Johnson Manufacturing   │ $45,000    │ 12/15/2024 │ 12/18/2024 │ ✓ Recorded │
│ 01/12/2025 │ 8912      │ Smith Electric Co       │ $8,750     │ 12/29/2024 │ 12/31/2024 │ ✓ Recorded │
│ 01/15/2025 │ 8920      │ Premier Logistics       │ $22,300    │ 12/31/2024 │ 12/31/2024 │ ✗ UNRECORD │
│ 01/18/2025 │ 8925      │ XYZ Services            │ $15,600    │ 01/05/2025 │ 01/08/2025 │ ✓ 2025 OK  │
│ 01/22/2025 │ 8931      │ Global Parts Inc        │ $35,000    │ 12/28/2024 │ 12/30/2024 │ ✗ UNRECORD │
├────────────┴───────────┴─────────────────────────┴────────────┴────────────┴────────────┴────────────┤
│ POTENTIAL UNRECORDED LIABILITIES:    $57,300    (2 items)                                            │
│ Proposed Adjustment: DR Expense / CR Accounts Payable                                                │
└──────────────────────────────────────────────────────────────────────────────────────────────────────┘
```

*The macro does not read receiving reports. "Goods Rec" is the column you add when you check each flagged item: an invoice dated after year-end is still a year-end liability if the goods or services were received before year-end.*

**TEST 3: VENDOR CONCENTRATION ANALYSIS**
```
┌──────────────────────────────────────────────────────────────────────────────────────────────────────┐
│ TEST 3: VENDOR CONCENTRATION                                                                         │
├────────────┬─────────────────────────────┬────────────────┬────────────┬─────────────────────────────┤
│ Vendor ID  │ Vendor Name                 │ Balance        │ % of Total │ Flag                        │
├────────────┼─────────────────────────────┼────────────────┼────────────┼─────────────────────────────┤
│ VEND-001   │ Major Supplier Corp         │ $215,000       │ 31.3%      │ ✗ HIGH CONCENTRATION        │
│ VEND-002   │ ABC Manufacturing           │ $125,400       │ 18.2%      │ ⚠ Monitor                   │
│ VEND-003   │ Smith Industries            │ $89,500        │ 13.0%      │ ⚠ Monitor                   │
│ VEND-004   │ Johnson Supply              │ $67,200        │ 9.8%       │ ✓ Normal                    │
│ VEND-005   │ Premier Parts               │ $45,350        │ 6.6%       │ ✓ Normal                    │
│ (Other)    │ Various (42 vendors)        │ $145,000       │ 21.1%      │ ✓ Normal                    │
├────────────┴─────────────────────────────┼────────────────┼────────────┼─────────────────────────────┤
│ TOTAL                                    │ $687,450       │ 100.0%     │ Top 3 = 62.5%               │
└──────────────────────────────────────────┴────────────────┴────────────┴─────────────────────────────┘
```

**AUDIT SUMMARY**
```
┌─────────────────────────────────────────────────────────────────┐
│ AUDIT SUMMARY                                                   │
├─────────────────────────────────────────────────────────────────┤
│ Total Accounts Payable:                  $687,450               │
│                                                                 │
│ Procedures Performed:                                           │
│   ✓ GL to sub-ledger reconciliation                             │
│   ✓ Search for unrecorded liabilities                           │
│   ✓ Vendor concentration analysis                               │
│   ☐ Vendor confirmations (manual)                               │
│   ☐ Purchase cutoff testing (manual)                            │
│                                                                 │
│ Proposed Adjustments:                                           │
│   • Record unrecorded liabilities: $57,300                      │
│                                                                 │
│ CONCLUSION:                                                     │
│ [Document conclusion]                                           │
└─────────────────────────────────────────────────────────────────┘
```

---

## Assertions Tested

| Assertion | Test | Pass Criteria |
|-----------|------|---------------|
| **Completeness** | Search for unrecorded liabilities | All period invoices recorded |
| **Existence** | Vendor confirmations | Balance confirmed |
| **Accuracy** | Invoice agreement | Amounts match support |
| **Cutoff** | Goods receipt timing | Proper period recorded |

---

## Common Exceptions

| Exception | Cause | Resolution |
|-----------|-------|------------|
| Unrecorded liability | Invoice not processed, or received after year-end | Confirm it is not already in accruals; propose adjustment |
| Vendor concentration | Single source risk | Disclose if significant |
| Old payables | Disputes, errors | Investigate; derecognize only when paid or legally released (ASC 405-20), and check state unclaimed-property law |
| Cutoff error | Wrong period | Propose adjustment |

---

[⬅️ Back to FS Auditing](../README.md) | [⬅️ Intangible Assets](./intangibles.md) | [➡️ Accrued Expenses](./accrued-expenses.md)
