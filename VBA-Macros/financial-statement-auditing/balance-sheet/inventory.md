# Inventory Audit VBA

*Educational only, provided "as is." Not professional advice. Back up your file before you run a macro. See the [full disclaimer](../../../README.md#important-disclaimer).*

> **Inventory Audit Automation** - VBA starting points for auditing inventory per GAAS/GAAP (ASC 330)

---

## Account Overview

| Item | Description |
|------|-------------|
| **GL Accounts** | 1200-1299 (typically) |
| **Assertions** | Existence, Valuation, Completeness, Rights |
| **Risk Level** | HIGH (valuation, obsolescence, fraud risk) |
| **Key Standards** | ASC 330 (Inventory), Lower of Cost or NRV |

---

## Required Inputs

### Input Sheet 1: `GL_Detail`
General ledger detail for inventory accounts

| Column | Header | Example |
|--------|--------|---------|
| A | `Date` | 12/31/2024 |
| B | `JE_Number` | JE-2024-3333 |
| C | `Account` | 1200 |
| D | `Account_Name` | Raw Materials |
| E | `Description` | Inventory adjustment |
| F | `Debit` | 25000 |
| G | `Credit` | 0 |

`GL_Detail` needs an opening-balance line per account (or all activity since inception) for balances to tie.

### Input Sheet 2: `Inventory_Listing`
Perpetual inventory listing at year-end

| Column | Header | Example |
|--------|--------|---------|
| A | `Item_Number` | SKU-001 |
| B | `Description` | Widget A |
| C | `Location` | Warehouse 1 |
| D | `Quantity` | 500 |
| E | `Unit_Cost` | 25.00 |
| F | `Extended_Cost` | 12500 |
| G | `Last_Sale_Date` | 11/15/2024 |
| H | `Last_Purchase_Date` | 12/01/2024 |

### Input Sheet 3: `Test_Counts`
Physical inventory test counts

| Column | Header | Example |
|--------|--------|---------|
| A | `Item_Number` | SKU-001 |
| B | `Description` | Widget A |
| C | `Book_Quantity` | 500 |
| D | `Count_Quantity` | 498 |
| E | `Unit_Cost` | 25.00 |

---

## Audit Procedures

### 1. Complete Inventory Audit Module

```vba
Sub AuditInventory()
    '================================================
    ' INVENTORY - COMPLETE AUDIT MODULE
    '
    ' INPUTS REQUIRED:
    '   - Sheet "GL_Detail" with inventory transactions
    '   - Sheet "Inventory_Listing" with perpetual inventory
    '   - Sheet "Test_Counts" with physical count results
    '
    ' OUTPUTS:
    '   - Creates "Inventory_Audit" worksheet
    '   - Reconciles GL to perpetual
    '   - Tests count accuracy
    '   - Analyzes obsolescence
    '   (Cost and NRV testing are separate: see TestInventoryNRV)
    '
    ' ASSERTIONS TESTED:
    '   - Existence (test counts)
    '   - Valuation (cost testing, NRV, obsolescence)
    '   - Completeness (GL to perpetual tie)
    '================================================

    ' PERIOD END - SET THIS for each engagement (default: last completed calendar year-end)
    Dim yearEnd As Date
    yearEnd = DateSerial(Year(Date) - 1, 12, 31)

    Dim wsGL As Worksheet
    Dim wsInv As Worksheet
    Dim wsCounts As Worksheet
    Dim wsAudit As Worksheet
    Dim lastRow As Long, i As Long
    Dim auditRow As Long

    ' Materiality thresholds
    Const MATERIALITY As Double = 50000
    Const TRIVIAL As Double = 2500
    Const OBSOLETE_DAYS As Long = 365  ' No sales in 1 year = flag as potentially obsolete
    Const COUNT_VARIANCE_PCT As Double = 0.02  ' 2% count variance threshold

    ' Validate required sheets
    On Error Resume Next
    Set wsGL = ThisWorkbook.Sheets("GL_Detail")
    Set wsInv = ThisWorkbook.Sheets("Inventory_Listing")
    Set wsCounts = ThisWorkbook.Sheets("Test_Counts")
    On Error GoTo 0

    If wsGL Is Nothing Or wsInv Is Nothing Then
        MsgBox "Required sheets not found." & vbCrLf & _
               "Please ensure GL_Detail and Inventory_Listing sheets exist.", vbCritical
        Exit Sub
    End If

    ' Create audit worksheet
    ' Excel asks before deleting a prior copy (any notes typed on it are lost). Cancel keeps it and stops the macro.
    On Error Resume Next
    ThisWorkbook.Sheets("Inventory_Audit").Delete
    Set wsAudit = ThisWorkbook.Sheets("Inventory_Audit")
    On Error GoTo 0
    If Not wsAudit Is Nothing Then Exit Sub

    Set wsAudit = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
    wsAudit.Name = "Inventory_Audit"

    Application.ScreenUpdating = False

    ' ========================================
    ' HEADER
    ' ========================================
    With wsAudit
        .Range("A1").Value = "INVENTORY - AUDIT WORKPAPER"
        .Range("A1").Font.Bold = True
        .Range("A1").Font.Size = 14

        .Range("A2").Value = "Period: " & Format(yearEnd, "mmmm d, yyyy")
        .Range("A3").Value = "Prepared: " & Environ("USERNAME") & " on " & Now
        .Range("A4").Value = "Materiality: " & Format(MATERIALITY, "$#,##0")

        auditRow = 6
    End With

    ' ========================================
    ' TEST 1: GL TO PERPETUAL RECONCILIATION
    ' ========================================
    With wsAudit
        .Cells(auditRow, 1).Value = "TEST 1: GL TO PERPETUAL INVENTORY RECONCILIATION"
        .Cells(auditRow, 1).Font.Bold = True
        .Cells(auditRow, 1).Interior.Color = RGB(0, 51, 102)
        .Cells(auditRow, 1).Font.Color = RGB(255, 255, 255)
        .Range(.Cells(auditRow, 1), .Cells(auditRow, 5)).Merge
        auditRow = auditRow + 2

        ' Calculate GL Balance
        Dim glBalance As Double
        glBalance = 0
        lastRow = wsGL.Cells(wsGL.Rows.Count, "A").End(xlUp).Row

        For i = 2 To lastRow
            If Left(wsGL.Cells(i, 3).Value, 2) = "12" And _
               OnOrBeforePeriodEnd(wsGL.Cells(i, 1).Value, yearEnd) Then  ' Inventory accounts
                glBalance = glBalance + wsGL.Cells(i, 6).Value - wsGL.Cells(i, 7).Value
            End If
        Next i

        ' Calculate Perpetual Balance
        Dim perpBalance As Double
        perpBalance = 0
        lastRow = wsInv.Cells(wsInv.Rows.Count, "A").End(xlUp).Row

        For i = 2 To lastRow
            perpBalance = perpBalance + wsInv.Cells(i, 6).Value  ' Extended cost
        Next i

        If perpBalance = 0 Then
            Application.ScreenUpdating = True
            MsgBox "Inventory_Listing column F totals zero. Check the listing.", vbCritical
            Exit Sub
        End If

        Dim reconDiff As Double
        reconDiff = glBalance - perpBalance

        .Cells(auditRow, 1).Value = "GL Balance (1200-1299):"
        .Cells(auditRow, 2).Value = glBalance
        auditRow = auditRow + 1

        .Cells(auditRow, 1).Value = "Perpetual Inventory Balance:"
        .Cells(auditRow, 2).Value = perpBalance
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
            .Cells(auditRow, 3).Value = "EXCEPTION - INVESTIGATE"
            .Cells(auditRow, 3).Interior.Color = RGB(255, 199, 206)
        End If

        .Range(.Cells(auditRow - 2, 2), .Cells(auditRow, 2)).NumberFormat = "_($* #,##0.00_);_($* (#,##0.00);_($* ""-""??_);_(@_)"
        auditRow = auditRow + 3
    End With

    ' ========================================
    ' TEST 2: INVENTORY TEST COUNTS
    ' ========================================
    If Not wsCounts Is Nothing Then
        With wsAudit
            .Cells(auditRow, 1).Value = "TEST 2: PHYSICAL COUNT TEST RESULTS"
            .Cells(auditRow, 1).Font.Bold = True
            .Cells(auditRow, 1).Interior.Color = RGB(0, 51, 102)
            .Cells(auditRow, 1).Font.Color = RGB(255, 255, 255)
            .Range(.Cells(auditRow, 1), .Cells(auditRow, 8)).Merge
            auditRow = auditRow + 2

            .Cells(auditRow, 1).Value = "Item #"
            .Cells(auditRow, 2).Value = "Description"
            .Cells(auditRow, 3).Value = "Book Qty"
            .Cells(auditRow, 4).Value = "Count Qty"
            .Cells(auditRow, 5).Value = "Variance"
            .Cells(auditRow, 6).Value = "Unit Cost"
            .Cells(auditRow, 7).Value = "$ Variance"
            .Cells(auditRow, 8).Value = "Status"
            .Range(.Cells(auditRow, 1), .Cells(auditRow, 8)).Font.Bold = True
            auditRow = auditRow + 1

            Dim countStart As Long
            countStart = auditRow

            Dim totalVariance As Double
            Dim grossVariance As Double  ' Overs and unders do not offset here
            Dim varianceCount As Long

            lastRow = wsCounts.Cells(wsCounts.Rows.Count, "A").End(xlUp).Row

            For i = 2 To lastRow
                Dim bookQty As Double
                Dim countQty As Double
                Dim qtyVar As Double
                Dim unitCost As Double
                Dim dollarVar As Double

                bookQty = wsCounts.Cells(i, 3).Value
                countQty = wsCounts.Cells(i, 4).Value
                unitCost = wsCounts.Cells(i, 5).Value
                qtyVar = countQty - bookQty
                dollarVar = qtyVar * unitCost

                .Cells(auditRow, 1).Value = wsCounts.Cells(i, 1).Value
                .Cells(auditRow, 2).Value = wsCounts.Cells(i, 2).Value
                .Cells(auditRow, 3).Value = bookQty
                .Cells(auditRow, 4).Value = countQty
                .Cells(auditRow, 5).Value = qtyVar
                .Cells(auditRow, 6).Value = unitCost
                .Cells(auditRow, 7).Value = dollarVar

                totalVariance = totalVariance + dollarVar
                grossVariance = grossVariance + Abs(dollarVar)

                ' Status based on variance
                If qtyVar = 0 Then
                    .Cells(auditRow, 8).Value = "EXACT MATCH"
                    .Cells(auditRow, 8).Interior.Color = RGB(198, 239, 206)
                ElseIf Abs(qtyVar) <= Abs(bookQty) * COUNT_VARIANCE_PCT Then
                    .Cells(auditRow, 8).Value = "Within tolerance"
                    .Cells(auditRow, 8).Interior.Color = RGB(255, 235, 156)
                Else
                    .Cells(auditRow, 8).Value = "VARIANCE - INVESTIGATE"
                    .Cells(auditRow, 8).Interior.Color = RGB(255, 199, 206)
                    varianceCount = varianceCount + 1
                End If

                auditRow = auditRow + 1
            Next i

            ' Summary
            auditRow = auditRow + 1
            .Cells(auditRow, 1).Value = "COUNT SUMMARY:"
            .Cells(auditRow, 1).Font.Bold = True
            auditRow = auditRow + 1

            .Cells(auditRow, 1).Value = "Items Tested:"
            .Cells(auditRow, 2).Value = lastRow - 1
            auditRow = auditRow + 1

            .Cells(auditRow, 1).Value = "Items with Variance:"
            .Cells(auditRow, 2).Value = varianceCount
            auditRow = auditRow + 1

            .Cells(auditRow, 1).Value = "Net $ Variance:"
            .Cells(auditRow, 2).Value = totalVariance
            .Cells(auditRow, 2).NumberFormat = "_($* #,##0.00_);_($* (#,##0.00);_($* ""-""??_);_(@_)"

            If grossVariance >= MATERIALITY Then
                .Cells(auditRow, 3).Value = "MATERIAL (GROSS) - INVESTIGATE"
                .Cells(auditRow, 3).Interior.Color = RGB(255, 199, 206)
            End If

            auditRow = auditRow + 1
            .Cells(auditRow, 1).Value = "Gross $ Variance (test items only):"
            .Cells(auditRow, 2).Value = grossVariance
            .Cells(auditRow, 2).NumberFormat = "_($* #,##0.00_);_($* (#,##0.00);_($* ""-""??_);_(@_)"

            .Range(.Cells(countStart, 6), .Cells(auditRow - 5, 7)).NumberFormat = "_($* #,##0.00_);_($* (#,##0.00);_($* ""-""??_);_(@_)"

            auditRow = auditRow + 3
        End With
    End If

    ' ========================================
    ' TEST 3: OBSOLESCENCE / SLOW-MOVING ANALYSIS
    ' ========================================
    With wsAudit
        .Cells(auditRow, 1).Value = "TEST 3: OBSOLESCENCE & SLOW-MOVING INVENTORY"
        .Cells(auditRow, 1).Font.Bold = True
        .Cells(auditRow, 1).Interior.Color = RGB(0, 51, 102)
        .Cells(auditRow, 1).Font.Color = RGB(255, 255, 255)
        .Range(.Cells(auditRow, 1), .Cells(auditRow, 7)).Merge
        auditRow = auditRow + 2

        .Cells(auditRow, 1).Value = "Item #"
        .Cells(auditRow, 2).Value = "Description"
        .Cells(auditRow, 3).Value = "Extended Cost"
        .Cells(auditRow, 4).Value = "Last Sale Date"
        .Cells(auditRow, 5).Value = "Days Since Sale"
        .Cells(auditRow, 6).Value = "Obsolete Risk"
        .Range(.Cells(auditRow, 1), .Cells(auditRow, 6)).Font.Bold = True
        auditRow = auditRow + 1

        Dim obsStart As Long
        obsStart = auditRow

        Dim obsoleteTotal As Double
        Dim slowTotal As Double

        lastRow = wsInv.Cells(wsInv.Rows.Count, "A").End(xlUp).Row

        For i = 2 To lastRow
            Dim lastSaleDate As Date
            Dim daysSinceSale As Long
            Dim extCost As Double

            extCost = wsInv.Cells(i, 6).Value

            If IsDate(wsInv.Cells(i, 7).Value) Then
                lastSaleDate = wsInv.Cells(i, 7).Value
                daysSinceSale = yearEnd - lastSaleDate

                ' Flag items with no sales in specified period
                If daysSinceSale > OBSOLETE_DAYS / 2 Then  ' Over 6 months
                    .Cells(auditRow, 1).Value = wsInv.Cells(i, 1).Value
                    .Cells(auditRow, 2).Value = wsInv.Cells(i, 2).Value
                    .Cells(auditRow, 3).Value = extCost
                    .Cells(auditRow, 4).Value = lastSaleDate
                    .Cells(auditRow, 5).Value = daysSinceSale

                    If daysSinceSale > OBSOLETE_DAYS Then
                        .Cells(auditRow, 6).Value = "POTENTIALLY OBSOLETE"
                        .Cells(auditRow, 6).Interior.Color = RGB(255, 199, 206)
                        obsoleteTotal = obsoleteTotal + extCost
                    Else
                        .Cells(auditRow, 6).Value = "Slow-Moving"
                        .Cells(auditRow, 6).Interior.Color = RGB(255, 235, 156)
                        slowTotal = slowTotal + extCost
                    End If

                    auditRow = auditRow + 1
                End If
            ElseIf extCost <> 0 Then
                ' No valid last-sale date: may never have sold, so do not skip it
                .Cells(auditRow, 1).Value = wsInv.Cells(i, 1).Value
                .Cells(auditRow, 2).Value = wsInv.Cells(i, 2).Value
                .Cells(auditRow, 3).Value = extCost
                .Cells(auditRow, 6).Value = "NO SALE DATE - INVESTIGATE"
                .Cells(auditRow, 6).Interior.Color = RGB(255, 199, 206)
                auditRow = auditRow + 1
            End If
        Next i

        .Range(.Cells(obsStart, 3), .Cells(auditRow, 3)).NumberFormat = "_($* #,##0_);_($* (#,##0);_($* ""-""??_);_(@_)"

        ' Summary
        auditRow = auditRow + 1
        .Cells(auditRow, 1).Value = "OBSOLESCENCE SUMMARY:"
        .Cells(auditRow, 1).Font.Bold = True
        auditRow = auditRow + 1

        .Cells(auditRow, 1).Value = "Potentially Obsolete (>" & OBSOLETE_DAYS & " days):"
        .Cells(auditRow, 2).Value = obsoleteTotal
        .Cells(auditRow, 3).Value = obsoleteTotal / perpBalance
        .Cells(auditRow, 3).NumberFormat = "0.0%"
        auditRow = auditRow + 1

        .Cells(auditRow, 1).Value = "Slow-Moving Inventory:"
        .Cells(auditRow, 2).Value = slowTotal
        .Cells(auditRow, 3).Value = slowTotal / perpBalance
        .Cells(auditRow, 3).NumberFormat = "0.0%"
        auditRow = auditRow + 1

        .Cells(auditRow, 1).Value = "Illustrative Write-Down (100% / 25%):"
        .Cells(auditRow, 2).Value = obsoleteTotal + (slowTotal * 0.25)  ' Placeholder rates - set from the entity's own disposal history
        .Cells(auditRow, 2).Font.Bold = True

        .Range(.Cells(obsStart, 2), .Cells(auditRow, 2)).NumberFormat = "_($* #,##0_);_($* (#,##0);_($* ""-""??_);_(@_)"

        auditRow = auditRow + 3
    End With

    ' ========================================
    ' TEST 4: INVENTORY BY CATEGORY
    ' ========================================
    With wsAudit
        .Cells(auditRow, 1).Value = "TEST 4: INVENTORY COMPOSITION"
        .Cells(auditRow, 1).Font.Bold = True
        .Cells(auditRow, 1).Interior.Color = RGB(0, 51, 102)
        .Cells(auditRow, 1).Font.Color = RGB(255, 255, 255)
        .Range(.Cells(auditRow, 1), .Cells(auditRow, 4)).Merge
        auditRow = auditRow + 2

        .Cells(auditRow, 1).Value = "Location"
        .Cells(auditRow, 2).Value = "Value"
        .Cells(auditRow, 3).Value = "% of Total"
        .Cells(auditRow, 4).Value = "Item Count"
        .Range(.Cells(auditRow, 1), .Cells(auditRow, 4)).Font.Bold = True
        auditRow = auditRow + 1

        Dim locStart As Long
        locStart = auditRow

        ' Aggregate by location
        Dim locDict As Object
        Set locDict = CreateObject("Scripting.Dictionary")

        lastRow = wsInv.Cells(wsInv.Rows.Count, "A").End(xlUp).Row

        For i = 2 To lastRow
            Dim loc As String
            Dim locAmt As Double

            loc = wsInv.Cells(i, 3).Value
            If loc = "" Then loc = "Unspecified"
            locAmt = wsInv.Cells(i, 6).Value

            If locDict.Exists(loc) Then
                locDict(loc) = Array(locDict(loc)(0) + locAmt, locDict(loc)(1) + 1)
            Else
                locDict.Add loc, Array(locAmt, 1)
            End If
        Next i

        Dim key As Variant
        Dim locData As Variant

        For Each key In locDict.Keys
            locData = locDict(key)
            .Cells(auditRow, 1).Value = key
            .Cells(auditRow, 2).Value = locData(0)
            .Cells(auditRow, 3).Value = locData(0) / perpBalance
            .Cells(auditRow, 4).Value = locData(1)
            auditRow = auditRow + 1
        Next key

        .Range(.Cells(locStart, 2), .Cells(auditRow - 1, 2)).NumberFormat = "_($* #,##0_);_($* (#,##0);_($* ""-""??_);_(@_)"
        .Range(.Cells(locStart, 3), .Cells(auditRow - 1, 3)).NumberFormat = "0.0%"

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

        .Cells(auditRow, 1).Value = "Total Inventory Balance:"
        .Cells(auditRow, 2).Value = perpBalance
        .Cells(auditRow, 2).NumberFormat = "_($* #,##0_);_($* (#,##0);_($* ""-""??_);_(@_)"
        auditRow = auditRow + 2

        .Cells(auditRow, 1).Value = "Procedures Performed:"
        auditRow = auditRow + 1

        .Cells(auditRow, 1).Value = "  " & ChrW(10003) & " GL to perpetual reconciliation"
        auditRow = auditRow + 1
        .Cells(auditRow, 1).Value = "  " & IIf(wsCounts Is Nothing, ChrW(9744), ChrW(10003)) & " Physical count testing"
        auditRow = auditRow + 1
        .Cells(auditRow, 1).Value = "  " & ChrW(10003) & " Obsolescence analysis"
        auditRow = auditRow + 1
        .Cells(auditRow, 1).Value = "  " & ChrW(10003) & " Location analysis"
        auditRow = auditRow + 1
        .Cells(auditRow, 1).Value = "  " & ChrW(9744) & " Cost testing (manual)"
        auditRow = auditRow + 1
        .Cells(auditRow, 1).Value = "  " & ChrW(9744) & " NRV testing (manual)"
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

    MsgBox "Inventory Audit Complete!" & vbCrLf & vbCrLf & _
           "Total Inventory: " & Format(perpBalance, "$#,##0") & vbCrLf & _
           "Review the Inventory_Audit worksheet.", vbInformation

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

## Lower of Cost or NRV Testing

Under ASC 330-10-35, lower of cost **and net realizable value** applies to inventory measured by any method other than LIFO or the retail inventory method (those stay at lower of cost or market). NRV is estimated selling price less reasonably predictable costs of completion, disposal, and transportation. A write-down sets a new cost basis; it is not reversed later if prices recover (ASC 330-10-35-14).

```vba
Sub TestInventoryNRV()
    '================================================
    ' Test Inventory at Lower of Cost or NRV
    ' Per ASC 330-10-35
    '================================================

    Dim wsInv As Worksheet
    Dim wsNRV As Worksheet
    Dim lastRow As Long
    Dim i As Long
    Dim nrvRow As Long
    Dim writeDownTotal As Double

    On Error Resume Next
    Set wsInv = ThisWorkbook.Sheets("Inventory_Listing")
    On Error GoTo 0

    If wsInv Is Nothing Then
        MsgBox "Inventory_Listing sheet required.", vbExclamation
        Exit Sub
    End If

    ' Create NRV testing worksheet
    ' Excel asks before deleting a prior copy (any notes typed on it are lost). Cancel keeps it and stops the macro.
    On Error Resume Next
    ThisWorkbook.Sheets("NRV_Testing").Delete
    Set wsNRV = ThisWorkbook.Sheets("NRV_Testing")
    On Error GoTo 0
    If Not wsNRV Is Nothing Then Exit Sub

    Set wsNRV = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
    wsNRV.Name = "NRV_Testing"

    Application.ScreenUpdating = False

    With wsNRV
        .Range("A1").Value = "LOWER OF COST OR NET REALIZABLE VALUE TEST"
        .Range("A1").Font.Bold = True
        .Range("A1").Font.Size = 14

        .Range("A2").Value = "Per ASC 330-10-35: Inventory measured at lower of cost or NRV"

        .Range("A4").Value = "Item #"
        .Range("B4").Value = "Description"
        .Range("C4").Value = "Quantity"
        .Range("D4").Value = "Unit Cost"
        .Range("E4").Value = "Selling Price"
        .Range("F4").Value = "Est. Costs to Complete/Sell"
        .Range("G4").Value = "NRV"
        .Range("H4").Value = "Lower of C/NRV"
        .Range("I4").Value = "Write-Down"
        .Range("J4").Value = "Status"
        .Range("A4:J4").Font.Bold = True
        .Range("A4:J4").Interior.Color = RGB(0, 51, 102)
        .Range("A4:J4").Font.Color = RGB(255, 255, 255)

        nrvRow = 5

        ' Prompt for selling prices (in real audit, would come from pricing data)
        MsgBox "For each item, enter the Selling Price in column E and Est. Costs to Sell in column F." & vbCrLf & _
               "The macro will calculate NRV and any required write-downs.", vbInformation

        lastRow = wsInv.Cells(wsInv.Rows.Count, "A").End(xlUp).Row

        For i = 2 To lastRow
            .Cells(nrvRow, 1).Value = wsInv.Cells(i, 1).Value
            .Cells(nrvRow, 2).Value = wsInv.Cells(i, 2).Value
            .Cells(nrvRow, 3).Value = wsInv.Cells(i, 4).Value  ' Quantity
            .Cells(nrvRow, 4).Value = wsInv.Cells(i, 5).Value  ' Unit cost

            ' Columns E and F are for user input
            .Cells(nrvRow, 5).Interior.Color = RGB(255, 255, 200)  ' Yellow for input
            .Cells(nrvRow, 6).Interior.Color = RGB(255, 255, 200)

            ' NRV = Selling Price - Costs to Sell
            .Cells(nrvRow, 7).Formula = "=IF(E" & nrvRow & "="""","""",E" & nrvRow & "-F" & nrvRow & ")"

            ' Lower of Cost or NRV
            .Cells(nrvRow, 8).Formula = "=IF(G" & nrvRow & "="""","""",MIN(D" & nrvRow & ",G" & nrvRow & "))"

            ' Write-down needed
            .Cells(nrvRow, 9).Formula = "=IF(G" & nrvRow & "="""",0,IF(G" & nrvRow & "<D" & nrvRow & ",(D" & nrvRow & "-G" & nrvRow & ")*C" & nrvRow & ",0))"

            ' Status
            .Cells(nrvRow, 10).Formula = "=IF(G" & nrvRow & "="""",""ENTER PRICE"",IF(G" & nrvRow & "<D" & nrvRow & ",""WRITE-DOWN NEEDED"",""OK""))"

            nrvRow = nrvRow + 1
        Next i

        ' Total write-down
        nrvRow = nrvRow + 1
        .Cells(nrvRow, 1).Value = "TOTAL WRITE-DOWN REQUIRED:"
        .Cells(nrvRow, 1).Font.Bold = True
        .Cells(nrvRow, 9).Formula = "=SUM(I5:I" & (nrvRow - 2) & ")"
        .Cells(nrvRow, 9).Font.Bold = True

        ' Conditional formatting
        .Range("J5:J" & nrvRow - 2).FormatConditions.Add Type:=xlTextString, String:="WRITE-DOWN", TextOperator:=xlContains
        .Range("J5:J" & nrvRow - 2).FormatConditions(1).Interior.Color = RGB(255, 199, 206)

        ' Format
        .Columns("A").ColumnWidth = 12
        .Columns("B").ColumnWidth = 25
        .Columns("C:J").ColumnWidth = 15
        .Range("D:I").NumberFormat = "_($* #,##0.00_);_($* (#,##0.00);_($* ""-""??_);_(@_)"

    End With

    Application.ScreenUpdating = True

    MsgBox "NRV testing template created!" & vbCrLf & _
           "Enter selling prices and costs to sell for each item.", vbInformation

End Sub
```

---

## Output Examples

> **Before relying on this output:** the layouts below are simplified illustrations with made-up data; the macro's own column headings and wording differ in places. A "PASS", "OK" or "RECONCILED" flag means only that two inputs agreed. It is not audit evidence that the inputs are right, and it does not replace the manual procedures listed as open.

### Generated `Inventory_Audit` Worksheet

**TEST 1: GL TO PERPETUAL RECONCILIATION**
```
┌─────────────────────────────────────────────────────────────────────────────────────┐
│ INVENTORY - AUDIT WORKPAPER                                                         │
│ Period: 12/31/2024                                                                  │
│ Materiality: $50,000                                                                │
├─────────────────────────────────────────────────────────────────────────────────────┤
│ TEST 1: GL TO PERPETUAL RECONCILIATION                                              │
├────────────────────────────────┬────────────────┬────────────────┬──────────────────┤
│ Description                    │ Amount         │ Reference      │ Status           │
├────────────────────────────────┼────────────────┼────────────────┼──────────────────┤
│ GL Balance - Accounts 1200-1299│ $2,456,780     │ TB             │                  │
│ Perpetual Inventory Listing    │ $2,456,780     │ System Report  │                  │
│ Difference                     │ $0.00          │                │ ✓ RECONCILED     │
└────────────────────────────────┴────────────────┴────────────────┴──────────────────┘
```

**TEST 2: TEST COUNT RESULTS**
```
┌──────────────────────────────────────────────────────────────────────────────────────────────────────┐
│ TEST 2: PHYSICAL COUNT TESTING                                                                       │
│ Sample Size: 25 items  |  Coverage: $875,420 (35.6% of total)                                        │
├───────────┬────────────────────────┬────────────┬────────────┬────────────┬───────────┬──────────────┤
│ Item #    │ Description            │ Book Qty   │ Count Qty  │ Difference │ Ext. Diff │ Status       │
├───────────┼────────────────────────┼────────────┼────────────┼────────────┼───────────┼──────────────┤
│ INV-1001  │ Widget Type A          │ 1,250      │ 1,250      │ 0          │ $0        │ ✓ AGREES     │
│ INV-1002  │ Component B-12         │ 3,400      │ 3,398      │ (2)        │ ($45)     │ ⚠ MINOR      │
│ INV-1003  │ Raw Material X         │ 850        │ 850        │ 0          │ $0        │ ✓ AGREES     │
│ INV-1004  │ Finished Good Z        │ 425        │ 419        │ (6)        │ ($1,254)  │ ⚠ MINOR      │
│ INV-1005  │ Assembly Part M        │ 2,100      │ 2,100      │ 0          │ $0        │ ✓ AGREES     │
│ ...       │ (20 more items)        │ ...        │ ...        │ ...        │ ...       │ ...          │
├───────────┴────────────────────────┴────────────┴────────────┴────────────┴───────────┴──────────────┤
│ SUMMARY:  Agrees: 23  |  Minor Variance: 2  |  Exceptions: 0  |  Total Variance: ($1,299)            │
└──────────────────────────────────────────────────────────────────────────────────────────────────────┘
```

*Minor = within the 2% tolerance (6 ÷ 425 = 1.4%). Tolerance is a screening setting; still find out why the counts differ.*

**TEST 3: OBSOLESCENCE ANALYSIS**
```
┌──────────────────────────────────────────────────────────────────────────────────────────────────────┐
│ TEST 3: OBSOLESCENCE/SLOW-MOVING INVENTORY ANALYSIS                                                  │
├───────────┬────────────────────────┬────────────┬────────────┬────────────┬──────────────────────────┤
│ Item #    │ Description            │ On-Hand    │ Ext. Cost  │ Last Sale  │ Status                   │
├───────────┼────────────────────────┼────────────┼────────────┼────────────┼──────────────────────────┤
│ INV-0215  │ Discontinued Part A    │ 500        │ $12,500    │ 03/15/2023 │ ✗ NO MOVEMENT >12 MO    │
│ INV-0318  │ Old Model Widget       │ 125        │ $8,750     │ 06/22/2023 │ ✗ NO MOVEMENT >12 MO    │
│ INV-0422  │ Slow-Moving Component  │ 850        │ $4,250     │ 05/15/2024 │ ⚠ SLOW MOVING            │
│ INV-0156  │ Legacy Assembly        │ 200        │ $15,000    │ 01/10/2023 │ ✗ NO MOVEMENT >12 MO    │
├───────────┴────────────────────────┴────────────┴────────────┴────────────┴──────────────────────────┤
│ Total No Movement >12 months:    $36,250                                                             │
│ Slow-Moving (6-12 months):       $4,250                                                              │
│ Obsolescence Reserve per Books:  $35,000                                                             │
│ Calculated Reserve Need:         $37,313   (100% × $36,250 + 25% × $4,250)                           │
│ Difference:                      $2,313       ✗ RESERVE MAY BE INADEQUATE                            │
└──────────────────────────────────────────────────────────────────────────────────────────────────────┘
```

**NRV TESTING** (separate macro, `TestInventoryNRV`)
```
┌──────────────────────────────────────────────────────────────────────────────────────────────────────┐
│ NET REALIZABLE VALUE TESTING (ASC 330)                                                               │
├───────────┬──────────────────┬──────────┬────────────┬────────────┬────────────┬─────────┬───────────┤
│ Item #    │ Description      │ Qty      │ Unit Cost  │ Sell Price │ Costs Sell │ NRV     │ Status    │
├───────────┼──────────────────┼──────────┼────────────┼────────────┼────────────┼─────────┼───────────┤
│ INV-1004  │ Finished Good Z  │ 419      │ $209.00    │ $250.00    │ $25.00     │ $225.00 │ ✓ OK      │
│ INV-1012  │ Product Line Y   │ 250      │ $175.00    │ $165.00    │ $15.00     │ $150.00 │ ✗ WRITE   │
│ INV-1018  │ Damaged Goods    │ 45       │ $89.00     │ $50.00     │ $10.00     │ $40.00  │ ✗ WRITE   │
├───────────┴──────────────────┴──────────┴────────────┴────────────┴────────────┴─────────┴───────────┤
│ TOTAL WRITE-DOWN REQUIRED:   $8,455                                                                  │
│   • INV-1012: 250 × ($175 - $150) = $6,250                                                           │
│   • INV-1018: 45 × ($89 - $40) = $2,205                                                              │
└──────────────────────────────────────────────────────────────────────────────────────────────────────┘
```

*Check that an item is not written down twice, once as obsolete and once under NRV, before proposing the combined adjustment.*

**AUDIT SUMMARY**
```
┌─────────────────────────────────────────────────────────────────┐
│ AUDIT SUMMARY                                                   │
├─────────────────────────────────────────────────────────────────┤
│ Total Inventory per GL:                  $2,456,780             │
│ Less: Obsolescence Reserve:              ($35,000)              │
│ Net Inventory:                           $2,421,780             │
│                                                                 │
│ Procedures Performed:                                           │
│   ✓ GL to perpetual reconciliation                              │
│   ✓ Physical count testing (25 items)                           │
│   ✓ Obsolescence/slow-moving analysis                           │
│   ✓ NRV testing per ASC 330                                     │
│   ☐ Cost testing/standard cost variance (manual)                │
│   ☐ Inventory in transit review (manual)                        │
│                                                                 │
│ Proposed Adjustments:                                           │
│   • Increase obsolescence reserve: $2,313                       │
│   • NRV write-down: $8,455                                      │
│   • Total: $10,768                                              │
│                                                                 │
│ CONCLUSION:                                                     │
│ [Document conclusion]                                           │
└─────────────────────────────────────────────────────────────────┘
```

---

## Assertions Tested

| Assertion | Test | Pass Criteria |
|-----------|------|---------------|
| **Existence** | Physical counts | Count = Book |
| **Valuation** | Cost testing, NRV, obsolescence | Lower of cost/NRV |
| **Completeness** | GL to perpetual tie | Balances agree |
| **Rights** | Title review | Company owns inventory |

---

[⬅️ Back to FS Auditing](../README.md) | [⬅️ AR](./accounts-receivable.md) | [➡️ Prepaid Expenses](./prepaids.md)
