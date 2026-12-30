# Financial Statements VBA Macros

*Educational only, provided "as is." Not professional advice. Back up your file before you run a macro. See the [full disclaimer](../../README.md#important-disclaimer).*

> **There's a VBA for That!** - Generate balance sheets, income statements, and financial analyses

---

## Quick Reference

| Macro | What It Does |
|-------|--------------|
| [CreateBalanceSheet](#create-balance-sheet) | Generate formatted balance sheet |
| [CreateIncomeStatement](#create-income-statement) | Generate P&L statement |
| [CreateComparativeStatements](#create-comparative-statements) | Side-by-side period comparison |
| [CalculateFinancialRatios](#calculate-financial-ratios) | Key financial ratios |
| [VarianceAnalysis](#variance-analysis) | Budget vs Actual analysis |
| [ConsolidateStatements](#consolidate-statements) | Combine multiple entities, with an eliminations column |
| [RollForwardBalances](#roll-forward-balances) | Roll balances to next period |
| [TrialBalanceToFinancials](#trial-balance-to-financials) | Convert TB to financial statements |
| [AddFootnotes](#add-footnotes) | Insert financial statement notes |
| [FormatAsFinancialStatement](#format-as-financial-statement) | Apply professional formatting |

> **Before you run these:** macros cannot be undone with Ctrl+Z, so save a copy of the workbook first. Output is a draft. A person must check classification, completeness and disclosures before anyone relies on it.

---

## Create Balance Sheet

Generate a formatted balance sheet from trial balance data.

**Trial balance rules used by both statement macros:** sheet `Trial_Balance`, headers in row 1, account number in A, name in B, balance in C. **Debits are positive and credits are negative.** Four-digit accounts: 1000-1499 current assets, 1500-1999 noncurrent assets, 2000-2499 current liabilities, 2500-2999 long-term liabilities, 3xxx equity, 4xxx revenue, 5xxx cost of goods sold, 6xxx-7xxx operating expenses, 8xxx-9xxx other income, other expense and taxes. Change the ranges in the code if your chart of accounts differs.

```vba
Sub CreateBalanceSheet()
    '================================================
    ' Create Balance Sheet from Trial Balance
    ' Assumes TB has Account#, AccountName, Balance columns
    ' (debits positive, credits negative; see rules above)
    '================================================

    Dim wsBS As Worksheet
    Dim wsTB As Worksheet
    Dim lastRow As Long
    Dim bsRow As Long
    Dim i As Long
    Dim acctNum As String
    Dim acctName As String
    Dim balance As Double

    ' Get Trial Balance sheet
    On Error Resume Next
    Set wsTB = ThisWorkbook.Sheets("Trial_Balance")
    On Error GoTo 0

    If wsTB Is Nothing Then
        MsgBox "Trial_Balance sheet not found.", vbExclamation
        Exit Sub
    End If

    Dim periodEnd As String
    periodEnd = InputBox("Balance sheet date:", "Balance Sheet", Format(DateSerial(Year(Date), Month(Date), 0), "mmmm d, yyyy"))
    If periodEnd = "" Then Exit Sub

    Dim wsOld As Object
    On Error Resume Next
    Set wsOld = ThisWorkbook.Sheets("Balance_Sheet")
    On Error GoTo 0
    If Not wsOld Is Nothing Then
        If MsgBox("Replace the existing Balance_Sheet sheet? Anything typed into it will be lost.", _
                  vbYesNo + vbExclamation) <> vbYes Then Exit Sub
        Application.DisplayAlerts = False
        wsOld.Delete
        Application.DisplayAlerts = True
    End If

    ' Create Balance Sheet
    Set wsBS = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
    wsBS.Name = "Balance_Sheet"

    Application.ScreenUpdating = False

    With wsBS
        ' Header
        .Range("A1").Value = "BALANCE SHEET"
        .Range("A1").Font.Bold = True
        .Range("A1").Font.Size = 14
        .Range("A2").Value = "As of " & periodEnd

        bsRow = 4

        ' ASSETS
        .Cells(bsRow, 1).Value = "ASSETS"
        .Cells(bsRow, 1).Font.Bold = True
        .Cells(bsRow, 1).Font.Size = 12
        bsRow = bsRow + 1

        ' Current Assets
        .Cells(bsRow, 1).Value = "Current Assets"
        .Cells(bsRow, 1).Font.Bold = True
        .Cells(bsRow, 1).Font.Italic = True
        bsRow = bsRow + 1

        lastRow = wsTB.Cells(wsTB.Rows.Count, "A").End(xlUp).Row

        ' Loop through TB for asset accounts (1000-1999)
        For i = 2 To lastRow
            acctNum = CStr(wsTB.Cells(i, 1).Value)
            acctName = wsTB.Cells(i, 2).Value
            balance = wsTB.Cells(i, 3).Value

            If Left(acctNum, 1) = "1" Then
                If Val(acctNum) < 1500 Then  ' Current Assets
                    .Cells(bsRow, 2).Value = acctName
                    .Cells(bsRow, 3).Value = balance
                    bsRow = bsRow + 1
                End If
            End If
        Next i

        ' Current Assets Total (totals start at the blank header row, so an empty
        ' section cannot create a circular reference)
        .Cells(bsRow, 2).Value = "Total Current Assets"
        .Cells(bsRow, 2).Font.Bold = True
        .Cells(bsRow, 3).Formula = "=SUM(C5:C" & (bsRow - 1) & ")"
        .Cells(bsRow, 3).Font.Bold = True
        Dim currentAssetsTotal As Long
        currentAssetsTotal = bsRow
        bsRow = bsRow + 2

        ' Noncurrent Assets
        .Cells(bsRow, 1).Value = "Noncurrent Assets"
        .Cells(bsRow, 1).Font.Bold = True
        .Cells(bsRow, 1).Font.Italic = True
        bsRow = bsRow + 1
        Dim fixedStart As Long
        fixedStart = bsRow

        For i = 2 To lastRow
            acctNum = CStr(wsTB.Cells(i, 1).Value)
            acctName = wsTB.Cells(i, 2).Value
            balance = wsTB.Cells(i, 3).Value

            If Left(acctNum, 1) = "1" And Val(acctNum) >= 1500 Then
                .Cells(bsRow, 2).Value = acctName
                .Cells(bsRow, 3).Value = balance
                bsRow = bsRow + 1
            End If
        Next i

        ' Noncurrent Assets Total
        .Cells(bsRow, 2).Value = "Total Noncurrent Assets"
        .Cells(bsRow, 2).Font.Bold = True
        .Cells(bsRow, 3).Formula = "=SUM(C" & (fixedStart - 1) & ":C" & (bsRow - 1) & ")"
        .Cells(bsRow, 3).Font.Bold = True
        bsRow = bsRow + 1

        ' TOTAL ASSETS
        .Cells(bsRow, 1).Value = "TOTAL ASSETS"
        .Cells(bsRow, 1).Font.Bold = True
        .Cells(bsRow, 3).Formula = "=C" & currentAssetsTotal & "+C" & (bsRow - 1)
        .Cells(bsRow, 3).Font.Bold = True
        .Range("A" & bsRow & ":C" & bsRow).Interior.Color = RGB(221, 235, 247)
        Dim totalAssets As Long
        totalAssets = bsRow
        bsRow = bsRow + 2

        ' LIABILITIES
        .Cells(bsRow, 1).Value = "LIABILITIES"
        .Cells(bsRow, 1).Font.Bold = True
        .Cells(bsRow, 1).Font.Size = 12
        bsRow = bsRow + 1

        ' Current Liabilities
        .Cells(bsRow, 1).Value = "Current Liabilities"
        .Cells(bsRow, 1).Font.Bold = True
        .Cells(bsRow, 1).Font.Italic = True
        bsRow = bsRow + 1
        Dim liabStart As Long
        liabStart = bsRow

        For i = 2 To lastRow
            acctNum = CStr(wsTB.Cells(i, 1).Value)
            acctName = wsTB.Cells(i, 2).Value
            balance = wsTB.Cells(i, 3).Value

            If Left(acctNum, 1) = "2" And Val(acctNum) < 2500 Then
                .Cells(bsRow, 2).Value = acctName
                .Cells(bsRow, 3).Value = -balance  ' Credit shown positive; a debit balance stays negative
                bsRow = bsRow + 1
            End If
        Next i

        ' Long-Term Liabilities
        .Cells(bsRow, 1).Value = "Long-Term Liabilities"
        .Cells(bsRow, 1).Font.Bold = True
        .Cells(bsRow, 1).Font.Italic = True
        bsRow = bsRow + 1

        For i = 2 To lastRow
            acctNum = CStr(wsTB.Cells(i, 1).Value)
            acctName = wsTB.Cells(i, 2).Value
            balance = wsTB.Cells(i, 3).Value

            If Left(acctNum, 1) = "2" And Val(acctNum) >= 2500 Then
                .Cells(bsRow, 2).Value = acctName
                .Cells(bsRow, 3).Value = -balance
                bsRow = bsRow + 1
            End If
        Next i

        ' Total Liabilities
        .Cells(bsRow, 2).Value = "Total Liabilities"
        .Cells(bsRow, 2).Font.Bold = True
        .Cells(bsRow, 3).Formula = "=SUM(C" & (liabStart - 1) & ":C" & (bsRow - 1) & ")"
        .Cells(bsRow, 3).Font.Bold = True
        Dim totalLiab As Long
        totalLiab = bsRow
        bsRow = bsRow + 2

        ' EQUITY
        .Cells(bsRow, 1).Value = "EQUITY"
        .Cells(bsRow, 1).Font.Bold = True
        .Cells(bsRow, 1).Font.Size = 12
        bsRow = bsRow + 1
        Dim equityStart As Long
        equityStart = bsRow

        For i = 2 To lastRow
            acctNum = CStr(wsTB.Cells(i, 1).Value)
            acctName = wsTB.Cells(i, 2).Value
            balance = wsTB.Cells(i, 3).Value

            If Left(acctNum, 1) = "3" Then
                .Cells(bsRow, 2).Value = acctName
                .Cells(bsRow, 3).Value = -balance  ' Deficits, treasury stock and draws stay negative
                bsRow = bsRow + 1
            End If
        Next i

        ' Income accounts not yet closed to equity (zero after year-end closing)
        Dim currentNI As Double
        For i = 2 To lastRow
            If Left(CStr(wsTB.Cells(i, 1).Value), 1) Like "[4-9]" Then
                currentNI = currentNI - wsTB.Cells(i, 3).Value
            End If
        Next i
        .Cells(bsRow, 2).Value = "Current Period Net Income"
        .Cells(bsRow, 3).Value = currentNI
        bsRow = bsRow + 1

        ' Total Equity
        .Cells(bsRow, 2).Value = "Total Equity"
        .Cells(bsRow, 2).Font.Bold = True
        .Cells(bsRow, 3).Formula = "=SUM(C" & (equityStart - 1) & ":C" & (bsRow - 1) & ")"
        .Cells(bsRow, 3).Font.Bold = True
        Dim totalEquity As Long
        totalEquity = bsRow
        bsRow = bsRow + 1

        ' TOTAL L&E
        .Cells(bsRow, 1).Value = "TOTAL LIABILITIES & EQUITY"
        .Cells(bsRow, 1).Font.Bold = True
        .Cells(bsRow, 3).Formula = "=C" & totalLiab & "+C" & totalEquity
        .Cells(bsRow, 3).Font.Bold = True
        .Range("A" & bsRow & ":C" & bsRow).Interior.Color = RGB(221, 235, 247)

        ' Balance check
        bsRow = bsRow + 2
        .Cells(bsRow, 2).Value = "Check: Assets - Liabilities - Equity (must be 0)"
        .Cells(bsRow, 3).Formula = "=ROUND(C" & totalAssets & "-C" & (bsRow - 2) & ",2)"

        ' Format
        .Columns("A").ColumnWidth = 5
        .Columns("B").ColumnWidth = 35
        .Columns("C").ColumnWidth = 18
        .Range("C:C").NumberFormat = "_($* #,##0_);_($* (#,##0);_($* ""-""_);_(@_)"

    End With

    Application.ScreenUpdating = True

    If wsBS.Cells(bsRow, 3).Value <> 0 Then
        MsgBox "Balance Sheet created, but it is OUT OF BALANCE by " & _
               Format(wsBS.Cells(bsRow, 3).Value, "#,##0.00") & "." & vbCrLf & _
               "Check the trial balance total, signs and account numbers.", vbExclamation
    Else
        MsgBox "Balance Sheet created and in balance.", vbInformation
    End If

End Sub
```

---

## Create Income Statement

Generate profit and loss statement.

```vba
Sub CreateIncomeStatement()
    '================================================
    ' Create Income Statement from Trial Balance
    '================================================

    Dim wsIS As Worksheet
    Dim wsTB As Worksheet
    Dim lastRow As Long
    Dim isRow As Long
    Dim i As Long
    Dim acctNum As String
    Dim acctName As String
    Dim balance As Double

    On Error Resume Next
    Set wsTB = ThisWorkbook.Sheets("Trial_Balance")
    On Error GoTo 0

    If wsTB Is Nothing Then
        MsgBox "Trial_Balance sheet not found.", vbExclamation
        Exit Sub
    End If

    Dim periodEnd As String
    periodEnd = InputBox("Period ending date:", "Income Statement", Format(DateSerial(Year(Date), Month(Date), 0), "mmmm d, yyyy"))
    If periodEnd = "" Then Exit Sub

    Dim wsOld As Object
    On Error Resume Next
    Set wsOld = ThisWorkbook.Sheets("Income_Statement")
    On Error GoTo 0
    If Not wsOld Is Nothing Then
        If MsgBox("Replace the existing Income_Statement sheet? Anything typed into it will be lost.", _
                  vbYesNo + vbExclamation) <> vbYes Then Exit Sub
        Application.DisplayAlerts = False
        wsOld.Delete
        Application.DisplayAlerts = True
    End If

    Set wsIS = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
    wsIS.Name = "Income_Statement"

    Application.ScreenUpdating = False

    With wsIS
        ' Header
        .Range("A1").Value = "INCOME STATEMENT"
        .Range("A1").Font.Bold = True
        .Range("A1").Font.Size = 14
        .Range("A2").Value = "For the Period Ending " & periodEnd

        isRow = 4
        lastRow = wsTB.Cells(wsTB.Rows.Count, "A").End(xlUp).Row

        ' REVENUE
        .Cells(isRow, 1).Value = "REVENUE"
        .Cells(isRow, 1).Font.Bold = True
        isRow = isRow + 1
        Dim revStart As Long
        revStart = isRow

        For i = 2 To lastRow
            acctNum = CStr(wsTB.Cells(i, 1).Value)
            acctName = wsTB.Cells(i, 2).Value
            balance = wsTB.Cells(i, 3).Value

            If Left(acctNum, 1) = "4" Then  ' Revenue accounts
                .Cells(isRow, 2).Value = acctName
                .Cells(isRow, 3).Value = -balance  ' Returns and discounts (debits) stay negative
                isRow = isRow + 1
            End If
        Next i

        ' Total Revenue
        .Cells(isRow, 2).Value = "Total Revenue"
        .Cells(isRow, 2).Font.Bold = True
        .Cells(isRow, 3).Formula = "=SUM(C" & (revStart - 1) & ":C" & (isRow - 1) & ")"
        .Cells(isRow, 3).Font.Bold = True
        .Range("A" & isRow & ":C" & isRow).Interior.Color = RGB(198, 239, 206)
        Dim totalRev As Long
        totalRev = isRow
        isRow = isRow + 2

        ' COST OF GOODS SOLD
        .Cells(isRow, 1).Value = "COST OF GOODS SOLD"
        .Cells(isRow, 1).Font.Bold = True
        isRow = isRow + 1
        Dim cogsStart As Long
        cogsStart = isRow

        For i = 2 To lastRow
            acctNum = CStr(wsTB.Cells(i, 1).Value)
            acctName = wsTB.Cells(i, 2).Value
            balance = wsTB.Cells(i, 3).Value

            If Left(acctNum, 1) = "5" Then  ' COGS accounts
                .Cells(isRow, 2).Value = acctName
                .Cells(isRow, 3).Value = balance
                isRow = isRow + 1
            End If
        Next i

        ' Total COGS
        .Cells(isRow, 2).Value = "Total Cost of Goods Sold"
        .Cells(isRow, 2).Font.Bold = True
        .Cells(isRow, 3).Formula = "=SUM(C" & (cogsStart - 1) & ":C" & (isRow - 1) & ")"
        .Cells(isRow, 3).Font.Bold = True
        Dim totalCOGS As Long
        totalCOGS = isRow
        isRow = isRow + 1

        ' GROSS PROFIT
        .Cells(isRow, 1).Value = "GROSS PROFIT"
        .Cells(isRow, 1).Font.Bold = True
        .Cells(isRow, 3).Formula = "=C" & totalRev & "-C" & totalCOGS
        .Cells(isRow, 3).Font.Bold = True
        .Range("A" & isRow & ":C" & isRow).Interior.Color = RGB(221, 235, 247)
        Dim grossProfit As Long
        grossProfit = isRow
        isRow = isRow + 2

        ' OPERATING EXPENSES
        .Cells(isRow, 1).Value = "OPERATING EXPENSES"
        .Cells(isRow, 1).Font.Bold = True
        isRow = isRow + 1
        Dim expStart As Long
        expStart = isRow

        For i = 2 To lastRow
            acctNum = CStr(wsTB.Cells(i, 1).Value)
            acctName = wsTB.Cells(i, 2).Value
            balance = wsTB.Cells(i, 3).Value

            If Left(acctNum, 1) = "6" Or Left(acctNum, 1) = "7" Then  ' Expense accounts
                .Cells(isRow, 2).Value = acctName
                .Cells(isRow, 3).Value = balance
                isRow = isRow + 1
            End If
        Next i

        ' Total Expenses
        .Cells(isRow, 2).Value = "Total Operating Expenses"
        .Cells(isRow, 2).Font.Bold = True
        .Cells(isRow, 3).Formula = "=SUM(C" & (expStart - 1) & ":C" & (isRow - 1) & ")"
        .Cells(isRow, 3).Font.Bold = True
        .Range("A" & isRow & ":C" & isRow).Interior.Color = RGB(255, 199, 206)
        Dim totalExp As Long
        totalExp = isRow
        isRow = isRow + 2

        ' OTHER INCOME / EXPENSE AND TAXES (8xxx-9xxx)
        .Cells(isRow, 1).Value = "OTHER (INCOME) EXPENSE AND TAXES"
        .Cells(isRow, 1).Font.Bold = True
        isRow = isRow + 1
        Dim otherStart As Long
        otherStart = isRow

        For i = 2 To lastRow
            acctNum = CStr(wsTB.Cells(i, 1).Value)
            If Left(acctNum, 1) = "8" Or Left(acctNum, 1) = "9" Then
                .Cells(isRow, 2).Value = wsTB.Cells(i, 2).Value
                .Cells(isRow, 3).Value = wsTB.Cells(i, 3).Value  ' Expense positive, income negative
                isRow = isRow + 1
            End If
        Next i

        .Cells(isRow, 2).Value = "Total Other (Income) Expense and Taxes"
        .Cells(isRow, 2).Font.Bold = True
        .Cells(isRow, 3).Formula = "=SUM(C" & (otherStart - 1) & ":C" & (isRow - 1) & ")"
        .Cells(isRow, 3).Font.Bold = True
        Dim totalOther As Long
        totalOther = isRow
        isRow = isRow + 2

        ' NET INCOME
        .Cells(isRow, 1).Value = "NET INCOME"
        .Cells(isRow, 1).Font.Bold = True
        .Cells(isRow, 1).Font.Size = 12
        .Cells(isRow, 3).Formula = "=C" & grossProfit & "-C" & totalExp & "-C" & totalOther
        .Cells(isRow, 3).Font.Bold = True
        .Range("A" & isRow & ":C" & isRow).Interior.Color = RGB(0, 51, 102)
        .Range("A" & isRow & ":C" & isRow).Font.Color = RGB(255, 255, 255)

        ' Format
        .Columns("A").ColumnWidth = 5
        .Columns("B").ColumnWidth = 35
        .Columns("C").ColumnWidth = 18
        .Range("C:C").NumberFormat = "_($* #,##0_);_($* (#,##0);_($* ""-""_);_(@_)"

    End With

    Application.ScreenUpdating = True

    MsgBox "Income Statement created!", vbInformation

End Sub
```

---

## Create Comparative Statements

Generate side-by-side period comparison.

```vba
Sub CreateComparativeStatements()
    '================================================
    ' Create Comparative Financial Statements
    ' Current Period vs Prior Period with Variance
    '================================================

    Dim ws As Worksheet
    Dim lastRow As Long
    Dim i As Long

    Set ws = ActiveSheet

    ' Assumes structure:
    ' Column A: Account Name
    ' Column B: Current Period
    ' Column C: Prior Period (or Budget)

    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row

    ' Add headers for variance columns
    ws.Range("D1").Value = "$ Variance"
    ws.Range("E1").Value = "% Variance"
    ws.Range("D1:E1").Font.Bold = True

    For i = 2 To lastRow
        If IsNumeric(ws.Cells(i, "B").Value) And IsNumeric(ws.Cells(i, "C").Value) Then
            ' $ Variance
            ws.Cells(i, "D").Formula = "=B" & i & "-C" & i

            ' % Variance (avoid divide by zero)
            ws.Cells(i, "E").Formula = "=IF(C" & i & "=0,""n/a"",(B" & i & "-C" & i & ")/ABS(C" & i & "))"
        End If
    Next i

    ' Format
    ws.Range("D:D").NumberFormat = "_($* #,##0_);_($* (#,##0);_($* ""-""_);_(@_)"
    ws.Range("E:E").NumberFormat = "0.0%"

    ' Red = decrease. A decrease is not always bad (for example, expenses).
    With ws.Range("D2:E" & lastRow).FormatConditions.Add(Type:=xlCellValue, Operator:=xlLess, Formula1:="0")
        .Font.Color = RGB(192, 0, 0)
    End With

    MsgBox "Comparative analysis added!", vbInformation

End Sub
```

---

## Calculate Financial Ratios

Calculate key financial ratios.

```vba
Sub CalculateFinancialRatios()
    '================================================
    ' Calculate Key Financial Ratios
    '================================================

    Dim wsRatios As Worksheet
    Dim currentAssets As Double
    Dim currentLiab As Double
    Dim inventory As Double
    Dim totalAssets As Double
    Dim totalLiab As Double
    Dim totalEquity As Double
    Dim revenue As Double
    Dim netIncome As Double
    Dim receivables As Double

    ' Get inputs
    currentAssets = Application.InputBox("Enter Current Assets:", "Ratios", Type:=1)
    currentLiab = Application.InputBox("Enter Current Liabilities:", "Ratios", Type:=1)
    inventory = Application.InputBox("Enter Inventory:", "Ratios", Type:=1)
    totalAssets = Application.InputBox("Enter Total Assets:", "Ratios", Type:=1)
    totalLiab = Application.InputBox("Enter Total Liabilities:", "Ratios", Type:=1)
    totalEquity = Application.InputBox("Enter Total Equity:", "Ratios", Type:=1)
    revenue = Application.InputBox("Enter Total Revenue:", "Ratios", Type:=1)
    netIncome = Application.InputBox("Enter Net Income:", "Ratios", Type:=1)
    receivables = Application.InputBox("Enter Accounts Receivable:", "Ratios", Type:=1)

    ' Every ratio needs these to be non-zero (Cancel also returns 0)
    If currentLiab = 0 Or totalAssets = 0 Or totalEquity = 0 Or revenue = 0 Or receivables = 0 Then
        MsgBox "Current liabilities, total assets, equity, revenue and receivables must all be entered and not zero.", vbExclamation
        Exit Sub
    End If

    Dim wsOld As Object
    On Error Resume Next
    Set wsOld = ThisWorkbook.Sheets("Financial_Ratios")
    On Error GoTo 0
    If Not wsOld Is Nothing Then
        If MsgBox("Replace the existing Financial_Ratios sheet? Anything typed into it will be lost.", _
                  vbYesNo + vbExclamation) <> vbYes Then Exit Sub
        Application.DisplayAlerts = False
        wsOld.Delete
        Application.DisplayAlerts = True
    End If

    ' Create ratios sheet. Uses ending balances; averages are often used for ROA, ROE and turnover.
    Set wsRatios = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
    wsRatios.Name = "Financial_Ratios"

    With wsRatios
        .Range("A1").Value = "FINANCIAL RATIO ANALYSIS"
        .Range("A1").Font.Bold = True
        .Range("A1").Font.Size = 14

        ' Liquidity Ratios
        .Range("A3").Value = "LIQUIDITY RATIOS"
        .Range("A3").Font.Bold = True
        .Range("A3").Interior.Color = RGB(0, 51, 102)
        .Range("A3").Font.Color = RGB(255, 255, 255)

        .Range("A4").Value = "Current Ratio"
        .Range("B4").Value = currentAssets / currentLiab
        .Range("C4").Value = "Current Assets / Current Liabilities"

        .Range("A5").Value = "Quick Ratio"
        .Range("B5").Value = (currentAssets - inventory) / currentLiab
        .Range("C5").Value = "(Current Assets - Inventory) / Current Liabilities"

        ' Leverage Ratios
        .Range("A7").Value = "LEVERAGE RATIOS"
        .Range("A7").Font.Bold = True
        .Range("A7").Interior.Color = RGB(0, 51, 102)
        .Range("A7").Font.Color = RGB(255, 255, 255)

        .Range("A8").Value = "Debt-to-Equity"
        .Range("B8").Value = totalLiab / totalEquity
        .Range("C8").Value = "Total Liabilities / Total Equity"

        .Range("A9").Value = "Debt Ratio"
        .Range("B9").Value = totalLiab / totalAssets
        .Range("C9").Value = "Total Liabilities / Total Assets"

        ' Profitability Ratios
        .Range("A11").Value = "PROFITABILITY RATIOS"
        .Range("A11").Font.Bold = True
        .Range("A11").Interior.Color = RGB(0, 51, 102)
        .Range("A11").Font.Color = RGB(255, 255, 255)

        .Range("A12").Value = "Profit Margin"
        .Range("B12").Value = netIncome / revenue
        .Range("C12").Value = "Net Income / Revenue"

        .Range("A13").Value = "Return on Assets (ROA)"
        .Range("B13").Value = netIncome / totalAssets
        .Range("C13").Value = "Net Income / Total Assets"

        .Range("A14").Value = "Return on Equity (ROE)"
        .Range("B14").Value = netIncome / totalEquity
        .Range("C14").Value = "Net Income / Total Equity"

        ' Activity Ratios
        .Range("A16").Value = "ACTIVITY RATIOS"
        .Range("A16").Font.Bold = True
        .Range("A16").Interior.Color = RGB(0, 51, 102)
        .Range("A16").Font.Color = RGB(255, 255, 255)

        .Range("A17").Value = "Receivables Turnover"
        .Range("B17").Value = revenue / receivables
        .Range("C17").Value = "Revenue / Accounts Receivable"

        .Range("A18").Value = "Days Sales Outstanding"
        .Range("B18").Value = 365 / (revenue / receivables)
        .Range("C18").Value = "365 / Receivables Turnover"

        .Range("A19").Value = "Asset Turnover"
        .Range("B19").Value = revenue / totalAssets
        .Range("C19").Value = "Revenue / Total Assets"

        ' Format
        .Columns("A").ColumnWidth = 25
        .Columns("B").ColumnWidth = 12
        .Columns("C").ColumnWidth = 45
        .Range("B:B").NumberFormat = "0.00"
        .Range("B12:B14").NumberFormat = "0.00%"

    End With

    MsgBox "Financial ratios calculated!", vbInformation

End Sub
```

---

## Variance Analysis

Create budget vs actual variance analysis.

```vba
Sub VarianceAnalysis()
    '================================================
    ' Budget vs Actual Variance Analysis
    '================================================

    Dim ws As Worksheet
    Dim lastRow As Long
    Dim i As Long
    Dim threshold As Double

    Set ws = ActiveSheet

    ' Get variance threshold
    threshold = Application.InputBox("Enter variance threshold % to highlight (e.g., 10 for 10%):", "Variance Analysis", 10, Type:=1)
    If threshold <= 0 Then Exit Sub  ' Cancel returns 0
    threshold = threshold / 100

    ' Assumes:
    ' Column A: Account
    ' Column B: Budget
    ' Column C: Actual

    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row

    ' Add variance columns
    ws.Range("D1").Value = "$ Variance"
    ws.Range("E1").Value = "% Variance"
    ws.Range("F1").Value = "Status"
    ws.Range("D1:F1").Font.Bold = True

    For i = 2 To lastRow
        If IsNumeric(ws.Cells(i, "B").Value) And IsNumeric(ws.Cells(i, "C").Value) Then

            ' $ Variance (Actual - Budget)
            ws.Cells(i, "D").Formula = "=C" & i & "-B" & i

            ' % Variance
            ws.Cells(i, "E").Formula = "=IF(B" & i & "=0,""n/a"",(C" & i & "-B" & i & ")/ABS(B" & i & "))"

            ' Status based on threshold. Any actual with no budget is flagged.
            ws.Cells(i, "F").Formula = "=IF(B" & i & "=0,IF(C" & i & "=0,""OK"",""INVESTIGATE"")," & _
                "IF(ABS(E" & i & ")>" & Trim(Str(threshold)) & ",""INVESTIGATE"",""OK""))"

        End If
    Next i

    ' Format
    ws.Range("D:D").NumberFormat = "_($* #,##0_);_($* (#,##0);_($* ""-""_);_(@_)"
    ws.Range("E:E").NumberFormat = "0.0%"

    ' Conditional formatting
    With ws.Range("F2:F" & lastRow).FormatConditions.Add(Type:=xlTextString, String:="INVESTIGATE", TextOperator:=xlContains)
        .Interior.Color = RGB(255, 199, 206)
    End With

    MsgBox "Variance analysis complete!" & vbCrLf & "Items over " & Format(threshold, "0.0%") & " are flagged.", vbInformation

End Sub
```

---

## Consolidate Statements

Combine multiple entity trial balances or statements, matched by account name.

**Setup:** name each entity's sheet `Entity_` plus the entity name (for example `Entity_Texas`). Headers go in rows 1-3; from row 4 down, account name in column A and amount in column C. Only sheets with that prefix are combined. Use the same sign convention in every entity, and convert foreign currencies first.

**This only adds the entities together.** It does not find or post eliminations. Enter intercompany balances, intercompany profit, and investment/equity eliminations in the Eliminations column yourself, plus any noncontrolling interest.

```vba
Sub ConsolidateStatements()
    '================================================
    ' Combine "Entity_..." sheets by account name
    ' Eliminations are entered manually afterwards
    '================================================

    Dim wsConsol As Worksheet
    Dim ws As Worksheet
    Dim rowDict As Object
    Dim lastRow As Long
    Dim consolRow As Long
    Dim i As Long
    Dim col As Long
    Dim entityCount As Long
    Dim acct As String
    Dim amt As Variant

    Dim wsOld As Object
    On Error Resume Next
    Set wsOld = ThisWorkbook.Sheets("Consolidated")
    On Error GoTo 0
    If Not wsOld Is Nothing Then
        If MsgBox("Replace the existing Consolidated sheet? Anything typed into it will be lost.", _
                  vbYesNo + vbExclamation) <> vbYes Then Exit Sub
        Application.DisplayAlerts = False
        wsOld.Delete
        Application.DisplayAlerts = True
    End If

    ' Create consolidation sheet
    Set wsConsol = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
    wsConsol.Name = "Consolidated"

    Set rowDict = CreateObject("Scripting.Dictionary")
    rowDict.CompareMode = vbTextCompare

    Application.ScreenUpdating = False

    With wsConsol
        .Range("A1").Value = "COMBINED ENTITIES AND CONSOLIDATED TOTAL"
        .Range("A1").Font.Bold = True
        .Range("A1").Font.Size = 14

        .Range("A3").Value = "Account"
        .Range("A3").Font.Bold = True

        col = 2
        consolRow = 3

        For Each ws In ThisWorkbook.Worksheets
            If LCase(Left(ws.Name, 7)) = "entity_" Then
                .Cells(3, col).Value = Mid(ws.Name, 8)
                .Cells(3, col).Font.Bold = True
                entityCount = entityCount + 1

                lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
                For i = 4 To lastRow
                    acct = Trim(CStr(ws.Cells(i, "A").Value))
                    amt = ws.Cells(i, "C").Value

                    If acct <> "" And Not IsEmpty(amt) And IsNumeric(amt) Then
                        ' New account: add a row. Known account: use its row.
                        If Not rowDict.Exists(acct) Then
                            consolRow = consolRow + 1
                            rowDict.Add acct, consolRow
                            .Cells(consolRow, 1).Value = acct
                        End If
                        ' Add, so an account listed twice is not overwritten
                        .Cells(rowDict(acct), col).Value = .Cells(rowDict(acct), col).Value + CDbl(amt)
                    End If
                Next i

                col = col + 1
            End If
        Next ws

        If entityCount = 0 Then
            Application.ScreenUpdating = True
            MsgBox "No sheets named Entity_... were found.", vbExclamation
            Exit Sub
        End If

        ' Eliminations (manual input) and consolidated total
        .Cells(3, col).Value = "ELIMINATIONS"
        .Cells(3, col).Font.Bold = True
        .Cells(3, col + 1).Value = "CONSOLIDATED"
        .Cells(3, col + 1).Font.Bold = True
        .Cells(3, col + 1).Interior.Color = RGB(0, 51, 102)
        .Cells(3, col + 1).Font.Color = RGB(255, 255, 255)

        For i = 4 To consolRow
            .Cells(i, col).Interior.Color = RGB(255, 255, 204)
            .Cells(i, col + 1).Formula = "=SUM(" & _
                .Range(.Cells(i, 2), .Cells(i, col)).Address(False, False) & ")"
        Next i

        ' Format
        .Columns("A").ColumnWidth = 35
        .Range(.Cells(4, 2), .Cells(consolRow + 1, col + 1)).NumberFormat = "_($* #,##0_);_($* (#,##0);_($* ""-""_);_(@_)"

    End With

    Application.ScreenUpdating = True

    MsgBox "Combined " & entityCount & " entities. Enter eliminations in the yellow column.", vbInformation

End Sub
```

---

## Roll Forward Balances

Roll balances to next period.

```vba
Sub RollForwardBalances()
    '================================================
    ' Roll Forward Balances to Next Period
    ' Works on a COPY of the active sheet. Rows whose current-period
    ' cell holds a formula (totals) are left alone.
    '================================================

    Dim wsSource As Worksheet
    Dim wsNew As Worksheet
    Dim newPeriod As String
    Dim lastRow As Long

    Set wsSource = ActiveSheet

    newPeriod = InputBox("Enter new period name:", "Roll Forward", Format(DateAdd("m", 1, Date), "yyyy-mm"))
    If newPeriod = "" Then Exit Sub

    ' Copy sheet
    wsSource.Copy After:=wsSource
    Set wsNew = ActiveSheet

    On Error Resume Next
    wsNew.Name = Left(newPeriod, 31)
    If Err.Number <> 0 Then
        MsgBox "That sheet name is in use or not allowed. The copy keeps the name " & wsNew.Name & ".", vbExclamation
    End If
    On Error GoTo 0

    With wsNew
        lastRow = .Cells(.Rows.Count, "A").End(xlUp).Row

        ' Move current to prior period column
        ' Assumes: Column B = Prior, Column C = Current

        Dim i As Long
        For i = 2 To lastRow
            If Not .Cells(i, "C").HasFormula Then
                ' Prior period = what was current
                .Cells(i, "B").Value = .Cells(i, "C").Value
                ' Clear current period
                .Cells(i, "C").ClearContents
            End If
        Next i

        ' Update period header
        .Range("C1").Value = newPeriod
        .Range("B1").Value = wsSource.Range("C1").Value

    End With

    MsgBox "Rolled forward to: " & newPeriod, vbInformation

End Sub
```

---

## Trial Balance to Financials

Convert trial balance to financial statement format.

```vba
Sub TrialBalanceToFinancials()
    '================================================
    ' Convert Trial Balance to Financial Statements
    '================================================

    ' Simply calls the Balance Sheet and Income Statement macros
    Call CreateBalanceSheet
    Call CreateIncomeStatement

    MsgBox "Finished. Check that the balance sheet is in balance.", vbInformation

End Sub
```

---

## Add Footnotes

Insert financial statement footnotes.

```vba
Sub AddFootnotes()
    '================================================
    ' Add Footnote Reference and Note
    ' Select the caption (text) cell first, not an amount
    '================================================

    Dim noteNum As Integer
    Dim noteText As String
    Dim notesRow As Long
    Dim ws As Worksheet

    Set ws = ActiveSheet

    ' Adding "(1)" to a number or formula would turn it into text and drop it from totals
    If ActiveCell.HasFormula Or IsNumeric(ActiveCell.Value) Then
        MsgBox "Select the caption cell, not an amount, a formula or a blank cell.", vbExclamation
        Exit Sub
    End If

    noteNum = Application.InputBox("Enter footnote number:", "Add Footnote", 1, Type:=1)
    If noteNum = 0 Then Exit Sub
    noteText = InputBox("Enter footnote text:", "Add Footnote", "")
    If noteText = "" Then Exit Sub

    ' Add reference to the caption
    ActiveCell.Value = ActiveCell.Value & " (" & noteNum & ")"

    ' Find or create footnotes section
    notesRow = Application.WorksheetFunction.Max( _
        ws.Cells(ws.Rows.Count, "A").End(xlUp).Row, ws.Cells(ws.Rows.Count, "B").End(xlUp).Row) + 1

    If IsError(Application.Match("NOTES:", ws.Columns("A"), 0)) Then
        ws.Cells(notesRow + 1, "A").Value = "NOTES:"
        ws.Cells(notesRow + 1, "A").Font.Bold = True
        notesRow = notesRow + 2
    End If

    ' Add footnote
    ws.Cells(notesRow, "A").Value = "(" & noteNum & ") " & noteText
    ws.Cells(notesRow, "A").Font.Size = 9

    MsgBox "Footnote added!", vbInformation

End Sub
```

---

## Format as Financial Statement

Apply professional financial statement formatting.

```vba
Sub FormatAsFinancialStatement()
    '================================================
    ' Apply Professional Financial Statement Formatting
    '================================================

    Dim ws As Worksheet
    Dim lastRow As Long
    Dim lastCol As Long

    Set ws = ActiveSheet
    lastRow = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    lastCol = ws.UsedRange.Column + ws.UsedRange.Columns.Count - 1
    If lastRow < 4 Or lastCol < 2 Then Exit Sub

    Application.ScreenUpdating = False

    With ws
        ' Font
        .Cells.Font.Name = "Calibri"
        .Cells.Font.Size = 11

        ' Number format for currency columns (B onwards, below the 3 title rows).
        ' This overwrites percentage and date formats: reapply those afterwards.
        .Range(.Cells(4, 2), .Cells(lastRow, lastCol)).NumberFormat = "_($* #,##0_);_($* (#,##0);_($* ""-""_);_(@_)"

        ' Column widths
        .Columns("A").ColumnWidth = 40
        Dim col As Long
        For col = 2 To lastCol
            .Columns(col).ColumnWidth = 15
        Next col

        ' Gridlines off
        ActiveWindow.DisplayGridlines = False

        ' Page setup
        .PageSetup.CenterHorizontally = True
        .PageSetup.TopMargin = Application.InchesToPoints(1)
        .PageSetup.BottomMargin = Application.InchesToPoints(0.75)
        .PageSetup.PrintTitleRows = "$1:$3"

    End With

    Application.ScreenUpdating = True

    MsgBox "Financial statement formatting applied!", vbInformation

End Sub
```

---

## Best Practices for Financial Statements

| Practice | Description |
|----------|-------------|
| **Consistent periods** | Always compare like periods |
| **Round appropriately** | Use consistent rounding |
| **Show all notes** | Reference footnotes for significant items |
| **Verify cross-foots** | Assets = Liabilities + Equity |
| **Document sources** | Track where numbers come from |

---

[⬅️ Back to VBA Macros](../README.md) | [🏠 Back to Home](../../README.md)
