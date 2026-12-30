# Audit Procedures VBA Macros

*Educational only, provided "as is." Not professional advice. Back up your file before you run a macro. See the [full disclaimer](../../README.md#important-disclaimer).*

> **There's a VBA for That!** - Sample selection, confirmations, testing, and audit documentation

---

## Quick Reference

| Macro | What It Does |
|-------|--------------|
| [RandomSampleSelection](#random-sample-selection) | Select random items for testing |
| [MonetaryUnitSampling](#monetary-unit-sampling) | MUS/PPS sampling |
| [StratifiedSample](#stratified-sample) | Sample by strata/population groups |
| [GenerateConfirmations](#generate-confirmations) | Create confirmation letters |
| [TrackConfirmationResponses](#track-confirmation-responses) | Monitor confirmation status |
| [TestFootings](#test-footings) | Verify mathematical accuracy |
| [CompareTwoListings](#compare-two-listings) | Match two populations, both directions |
| [AgeReceivables](#age-receivables) | AR aging analysis |
| [SubsequentReceiptsTesting](#subsequent-receipts-testing) | Test subsequent collections |
| [CutoffTesting](#cutoff-testing) | Revenue/expense cutoff |

**Before you use these:** run them on a copy (macros cannot be undone), and remove or exclude total rows from the population first. They select and flag items only. Sample size, evaluation of errors and conclusions are professional judgments under the standards that apply to your engagement (for example AU-C 530 and AU-C 505, or PCAOB AS 2315 and AS 2310). Reconcile the population to the general ledger before sampling, and document the parameters used.

---

## Random Sample Selection

Select random items from a population for testing.

```vba
Sub RandomSampleSelection()
    '================================================
    ' Random Sample Selection
    ' Selects random items from population (different every run)
    '================================================

    Randomize
    SelectRandomItems "Sample"

End Sub

Private Sub SelectRandomItems(ByVal headerText As String)
    ' Shared by RandomSampleSelection and RandomSampleWithSeed.
    ' Assumes a header in row 1, no total row, and no gaps at the bottom of column A.

    Dim ws As Worksheet
    Dim lastRow As Long
    Dim sampleSize As Long
    Dim popSize As Long
    Dim randomRow As Long
    Dim selectedRows As Collection
    Dim markerCol As Long

    Set ws = ActiveSheet
    Set selectedRows = New Collection

    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    popSize = lastRow - 1  ' Excluding header

    sampleSize = Application.InputBox("Enter sample size:", "Random Sample", 25, Type:=1)
    If sampleSize < 1 Then Exit Sub

    If sampleSize > popSize Then
        MsgBox "Sample size cannot exceed population (" & popSize & ").", vbExclamation
        Exit Sub
    End If

    markerCol = Application.InputBox("Enter column number for sample marker:", "Random Sample", ws.UsedRange.Column + ws.UsedRange.Columns.Count, Type:=1)
    If markerCol < 1 Then Exit Sub
    If Application.WorksheetFunction.CountA(ws.Columns(markerCol)) > 0 Then
        MsgBox "Column " & markerCol & " is not empty. Choose an empty column.", vbExclamation
        Exit Sub
    End If

    ' Header for marker column
    ws.Cells(1, markerCol).Value = headerText
    ws.Cells(1, markerCol).Font.Bold = True

    ' Select random rows
    Do While selectedRows.Count < sampleSize
        randomRow = Int((popSize * Rnd) + 2)  ' +2 because row 1 is header

        ' Check if already selected
        On Error Resume Next
        selectedRows.Add randomRow, CStr(randomRow)
        If Err.Number = 0 Then
            ' Mark as selected
            ws.Cells(randomRow, markerCol).Value = "X"
            ws.Cells(randomRow, markerCol).Interior.Color = RGB(255, 255, 0)
        End If
        On Error GoTo 0
    Loop

    MsgBox "Selected " & sampleSize & " random items." & vbCrLf & _
           "Marked in column " & markerCol, vbInformation

End Sub

Sub RandomSampleWithSeed()
    '================================================
    ' Random Sample with Seed for Reproducibility
    ' Same seed + same population in the same order = same sample.
    ' The seed is written in the header so the selection can be re-performed.
    '================================================

    Dim seed As Long

    seed = Application.InputBox("Enter random seed (for reproducibility):", "Random Seed", 12345, Type:=1)
    If seed = 0 Then Exit Sub

    ' Rnd(-1) immediately before Randomize is what makes the sequence repeat
    Rnd (-1)
    Randomize seed

    SelectRandomItems "Sample (seed " & seed & ")"

End Sub
```

---

## Monetary Unit Sampling

Probability Proportional to Size (PPS) sampling, by fixed interval with a random start. An item larger than the interval is always selected and can contain more than one sampling point, so the number of *items* may be lower than the sample size.

MUS is directed at **overstatement**. Zero and credit balances have no chance of selection here, so the macro labels them for separate testing.

```vba
Sub MonetaryUnitSampling()
    '================================================
    ' Monetary Unit Sampling (MUS/PPS)
    ' Selects items based on cumulative dollar amounts
    ' Positive amounts only; header in row 1, no total row
    '================================================

    Dim ws As Worksheet
    Dim lastRow As Long
    Dim totalPop As Double
    Dim sampleSize As Long
    Dim samplingInterval As Double
    Dim randomStart As Double
    Dim cumulativeTotal As Double
    Dim nextSamplePoint As Double
    Dim amountCol As Long
    Dim markerCol As Long
    Dim i As Long
    Dim itemsSelected As Long
    Dim hits As Long, totalHits As Long
    Dim excludedCount As Long
    Dim excludedTotal As Double
    Dim amt As Double

    Set ws = ActiveSheet

    amountCol = Application.InputBox("Enter column number containing AMOUNTS:", "MUS Sampling", 3, Type:=1)
    If amountCol = 0 Then Exit Sub

    sampleSize = Application.InputBox("Enter desired sample size:", "MUS Sampling", 25, Type:=1)
    If sampleSize < 1 Then Exit Sub

    lastRow = ws.Cells(ws.Rows.Count, amountCol).End(xlUp).Row
    markerCol = ws.UsedRange.Column + ws.UsedRange.Columns.Count

    ' Stop on text, errors or blanks in the amount column rather than skip them silently
    For i = 2 To lastRow
        If IsEmpty(ws.Cells(i, amountCol).Value) Or Not Application.WorksheetFunction.IsNumber(ws.Cells(i, amountCol)) Then
            MsgBox "Row " & i & " has no numeric amount. Fix the data first.", vbExclamation
            Exit Sub
        End If
    Next i

    ' Calculate total population value (positive items only)
    For i = 2 To lastRow
        If ws.Cells(i, amountCol).Value > 0 Then totalPop = totalPop + ws.Cells(i, amountCol).Value
    Next i
    If totalPop <= 0 Then
        MsgBox "No positive amounts found.", vbExclamation
        Exit Sub
    End If

    ' Calculate sampling interval
    samplingInterval = totalPop / sampleSize

    ' Random start between 0 and sampling interval
    Randomize
    randomStart = Rnd * samplingInterval   ' Write this down: it is needed to re-perform the selection

    ' Headers
    ws.Cells(1, markerCol).Value = "MUS Sample"
    ws.Cells(1, markerCol).Font.Bold = True
    ws.Cells(1, markerCol + 1).Value = "Cumulative $"
    ws.Cells(1, markerCol + 1).Font.Bold = True

    ' Select items
    cumulativeTotal = 0
    nextSamplePoint = randomStart
    itemsSelected = 0

    Application.ScreenUpdating = False

    For i = 2 To lastRow
        amt = ws.Cells(i, amountCol).Value

        If amt <= 0 Then
            ws.Cells(i, markerCol).Value = "Zero/credit - test separately"
            excludedCount = excludedCount + 1
            excludedTotal = excludedTotal + amt
        Else
            cumulativeTotal = cumulativeTotal + amt

            ' Count every sample point that falls inside this item
            hits = 0
            Do While cumulativeTotal > nextSamplePoint And totalHits < sampleSize
                hits = hits + 1
                totalHits = totalHits + 1
                nextSamplePoint = randomStart + totalHits * samplingInterval
            Loop

            If hits > 0 Then
                ws.Cells(i, markerCol).Value = IIf(hits = 1, "X", "X (" & hits & " hits)")
                ws.Cells(i, markerCol).Interior.Color = RGB(255, 255, 0)
                itemsSelected = itemsSelected + 1
            End If
        End If

        ' Record cumulative total
        ws.Cells(i, markerCol + 1).Value = cumulativeTotal
    Next i

    Application.ScreenUpdating = True

    MsgBox "MUS SAMPLING COMPLETE" & vbCrLf & vbCrLf & _
           "Positive Population Total: " & Format(totalPop, "$#,##0.00") & vbCrLf & _
           "Zero/Credit Items Excluded: " & excludedCount & " (" & Format(excludedTotal, "$#,##0.00") & ")" & vbCrLf & _
           "Sampling Interval: " & Format(samplingInterval, "$#,##0.00") & vbCrLf & _
           "Random Start: " & Format(randomStart, "$#,##0.00") & vbCrLf & _
           "Sampling Points: " & totalHits & " in " & itemsSelected & " items", vbInformation

End Sub
```

---

## Stratified Sample

Sample by population strata.

```vba
Sub StratifiedSample()
    '================================================
    ' Stratified Random Sampling
    ' Tests 100% of HIGH items and a chosen number from each lower stratum
    '================================================

    Dim ws As Worksheet
    Dim lastRow As Long
    Dim amountCol As Long
    Dim markerCol As Long
    Dim i As Long
    Dim totalSample As Long

    ' Define strata thresholds
    Dim highThreshold As Double
    Dim medThreshold As Double
    Dim highSample As Long, medSample As Long, lowSample As Long
    Dim highCount As Long, medCount As Long, lowCount As Long

    Set ws = ActiveSheet

    amountCol = Application.InputBox("Enter AMOUNT column:", "Stratified Sample", 3, Type:=1)
    If amountCol = 0 Then Exit Sub

    highThreshold = Application.InputBox("Enter HIGH stratum threshold (test 100%):", "Stratified Sample", 10000, Type:=1)
    If highThreshold <= 0 Then Exit Sub
    medThreshold = Application.InputBox("Enter MEDIUM stratum threshold:", "Stratified Sample", 1000, Type:=1)
    If medThreshold <= 0 Or medThreshold >= highThreshold Then
        MsgBox "The medium threshold must be above 0 and below the high threshold.", vbExclamation
        Exit Sub
    End If

    medSample = Application.InputBox("Sample size for MEDIUM stratum:", "Stratified Sample", 15, Type:=1)
    lowSample = Application.InputBox("Sample size for LOW stratum:", "Stratified Sample", 10, Type:=1)

    lastRow = ws.Cells(ws.Rows.Count, amountCol).End(xlUp).Row
    markerCol = ws.UsedRange.Column + ws.UsedRange.Columns.Count

    For i = 2 To lastRow
        If Not Application.WorksheetFunction.IsNumber(ws.Cells(i, amountCol)) Then
            MsgBox "Row " & i & " has no numeric amount. Fix the data first.", vbExclamation
            Exit Sub
        End If
    Next i

    ' Headers
    ws.Cells(1, markerCol).Value = "Stratum"
    ws.Cells(1, markerCol + 1).Value = "Sample"
    ws.Cells(1, markerCol).Font.Bold = True
    ws.Cells(1, markerCol + 1).Font.Bold = True

    Application.ScreenUpdating = False

    ' First pass: Assign strata and select all high items
    For i = 2 To lastRow
        If Abs(ws.Cells(i, amountCol).Value) >= highThreshold Then
            ws.Cells(i, markerCol).Value = "HIGH"
            ws.Cells(i, markerCol + 1).Value = "X"
            ws.Cells(i, markerCol + 1).Interior.Color = RGB(255, 199, 206)  ' Red
            highCount = highCount + 1
        ElseIf Abs(ws.Cells(i, amountCol).Value) >= medThreshold Then
            ws.Cells(i, markerCol).Value = "MEDIUM"
            medCount = medCount + 1
        Else
            ws.Cells(i, markerCol).Value = "LOW"
            lowCount = lowCount + 1
        End If
    Next i

    ' Random sample from medium stratum
    Dim medSelected As Long
    Randomize   ' For a repeatable selection use: Rnd (-1): Randomize 12345
    Do While medSelected < medSample And medSelected < medCount
        i = Int((lastRow - 1) * Rnd) + 2
        If ws.Cells(i, markerCol).Value = "MEDIUM" And ws.Cells(i, markerCol + 1).Value = "" Then
            ws.Cells(i, markerCol + 1).Value = "X"
            ws.Cells(i, markerCol + 1).Interior.Color = RGB(255, 235, 156)  ' Yellow
            medSelected = medSelected + 1
        End If
    Loop

    ' Random sample from low stratum
    Dim lowSelected As Long
    Do While lowSelected < lowSample And lowSelected < lowCount
        i = Int((lastRow - 1) * Rnd) + 2
        If ws.Cells(i, markerCol).Value = "LOW" And ws.Cells(i, markerCol + 1).Value = "" Then
            ws.Cells(i, markerCol + 1).Value = "X"
            ws.Cells(i, markerCol + 1).Interior.Color = RGB(198, 239, 206)  ' Green
            lowSelected = lowSelected + 1
        End If
    Loop

    Application.ScreenUpdating = True

    totalSample = highCount + medSelected + lowSelected

    MsgBox "STRATIFIED SAMPLE COMPLETE" & vbCrLf & vbCrLf & _
           "HIGH (100%): " & highCount & " items" & vbCrLf & _
           "MEDIUM: " & medSelected & " of " & medCount & vbCrLf & _
           "LOW: " & lowSelected & " of " & lowCount & vbCrLf & _
           "TOTAL SAMPLE: " & totalSample, vbInformation

End Sub
```

Strata are assigned by absolute amount, so large credits fall in HIGH. Project any errors found stratum by stratum.

---

## Generate Confirmations

Create draft positive confirmation letters from an AR/AP listing.

A confirmation request comes **from the client**: put it on client letterhead and have the client sign it. The **auditor** controls selection, addresses, sending and receipt of replies, and performs alternative procedures for non-responses. Adapt the wording to your firm's approved form. The macro stops if "Conf-1" already exists.

```vba
Sub GenerateConfirmations()
    '================================================
    ' Generate Confirmation Letters
    ' Creates individual confirmation letters from AR/AP listing
    '================================================

    Dim wsData As Worksheet
    Dim wsConf As Worksheet
    Dim wbOut As Workbook
    Dim lastRow As Long
    Dim i As Long
    Dim confNum As Long
    Dim companyName As String
    Dim address As String
    Dim balance As Double

    Set wsData = ActiveSheet
    Set wbOut = wsData.Parent

    ' Do not mix a new run with letters from an earlier one
    On Error Resume Next
    Set wsConf = wbOut.Worksheets("Conf-1")
    On Error GoTo 0
    If Not wsConf Is Nothing Then
        MsgBox "Confirmation sheets already exist. Move or delete them first.", vbExclamation
        Exit Sub
    End If

    ' Assumes columns: A=Company, B=Address, C=City/State/Zip, D=Balance,
    '                  E="X" or "Confirm" to select; F is overwritten with the letter number
    lastRow = wsData.Cells(wsData.Rows.Count, "A").End(xlUp).Row

    Application.ScreenUpdating = False

    confNum = 0

    For i = 2 To lastRow
        ' Check if marked for confirmation
        If wsData.Cells(i, "E").Value = "X" Or wsData.Cells(i, "E").Value = "Confirm" Then

            confNum = confNum + 1
            companyName = wsData.Cells(i, "A").Value
            address = wsData.Cells(i, "B").Value & vbLf & wsData.Cells(i, "C").Value
            balance = wsData.Cells(i, "D").Value

            ' Create confirmation sheet
            Set wsConf = wbOut.Sheets.Add(After:=wbOut.Sheets(wbOut.Sheets.Count))
            wsConf.Name = "Conf-" & confNum

            With wsConf
                .Range("A1").Value = "[CLIENT NAME - use client letterhead]"
                .Range("A2").Value = "[Client address]"
                .Range("A3").Value = "[Client city, state ZIP]"

                .Range("A5").Value = Format(Date, "mmmm d, yyyy")

                .Range("A7").Value = companyName
                .Range("A8").Value = address

                .Range("A11").Value = "RE: Confirmation of Account Balance"
                .Range("A11").Font.Bold = True

                .Range("A13").Value = "Dear Sir or Madam:"

                .Range("A15").Value = "In connection with an audit of our financial statements by [AUDITOR NAME], please confirm"
                .Range("A16").Value = "directly to our auditors the balance between us as of [DATE]. This is not a request for payment."

                .Range("A18").Value = "Our records show the following balance [owed by you to us / owed by us to you]:"

                .Range("A20").Value = "Balance: " & Format(balance, "$#,##0.00")
                .Range("A20").Font.Bold = True
                .Range("A20").Font.Size = 12

                .Range("A23").Value = "Please indicate below whether this agrees with your records. If not, please provide details"
                .Range("A24").Value = "of any differences on the reverse side of this letter."

                .Range("A25").Value = "[Client authorized signature, name and title]"

                .Range("A27").Value = "___ The balance shown is CORRECT"
                .Range("A28").Value = "___ The balance shown is INCORRECT (see reverse for details)"

                .Range("A31").Value = "Signature: _______________________________"
                .Range("A32").Value = "Title: _______________________________"
                .Range("A33").Value = "Date: _______________________________"

                .Range("A36").Value = "Please return this confirmation directly to:"
                .Range("A37").Value = "[AUDITOR ADDRESS]"

                ' Store confirmation number reference
                wsData.Cells(i, "F").Value = "Conf-" & confNum

            End With

        End If
    Next i

    Application.ScreenUpdating = True

    MsgBox "Generated " & confNum & " confirmation letters.", vbInformation

End Sub
```

---

## Track Confirmation Responses

Monitor confirmation status and responses. **Note:** this replaces any validation and conditional formatting already in column E.

```vba
Sub TrackConfirmationResponses()
    '================================================
    ' Track Confirmation Responses
    '================================================

    Dim ws As Worksheet
    Dim lastRow As Long
    Dim i As Long
    Dim sentCount As Long, receivedCount As Long, agreedCount As Long
    Dim exceptionCount As Long, noResponseCount As Long, altCount As Long

    Set ws = ActiveSheet

    ' Assumes columns: A=Company, B=Balance, C=Sent Date, D=Response Date, E=Status, F=Difference
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    If lastRow < 2 Then
        MsgBox "No confirmations listed.", vbExclamation
        Exit Sub
    End If

    ' Add Status dropdown if not exists
    On Error Resume Next
    ws.Range("E2:E" & lastRow).Validation.Delete
    ws.Range("E2:E" & lastRow).Validation.Add _
        Type:=xlValidateList, _
        AlertStyle:=xlValidAlertStop, _
        Formula1:="Sent,Received-Agrees,Received-Exception,No Response,Alternative Procedure"
    On Error GoTo 0

    ' Count statuses
    For i = 2 To lastRow
        Select Case ws.Cells(i, "E").Value
            Case "Sent"
                sentCount = sentCount + 1
            Case "Received-Agrees"
                receivedCount = receivedCount + 1
                agreedCount = agreedCount + 1
            Case "Received-Exception"
                receivedCount = receivedCount + 1
                exceptionCount = exceptionCount + 1
            Case "No Response"
                noResponseCount = noResponseCount + 1
            Case "Alternative Procedure"
                altCount = altCount + 1
        End Select
    Next i

    ' Conditional formatting
    ws.Range("E2:E" & lastRow).FormatConditions.Delete

    ws.Range("E2:E" & lastRow).FormatConditions.Add Type:=xlTextString, String:="Agrees", TextOperator:=xlContains
    ws.Range("E2:E" & lastRow).FormatConditions(1).Interior.Color = RGB(198, 239, 206)

    ws.Range("E2:E" & lastRow).FormatConditions.Add Type:=xlTextString, String:="Exception", TextOperator:=xlContains
    ws.Range("E2:E" & lastRow).FormatConditions(2).Interior.Color = RGB(255, 199, 206)

    ws.Range("E2:E" & lastRow).FormatConditions.Add Type:=xlTextString, String:="No Response", TextOperator:=xlContains
    ws.Range("E2:E" & lastRow).FormatConditions(3).Interior.Color = RGB(255, 235, 156)

    MsgBox "CONFIRMATION STATUS SUMMARY" & vbCrLf & vbCrLf & _
           "Total Confirmations: " & (lastRow - 1) & vbCrLf & _
           "Sent (awaiting): " & sentCount & vbCrLf & _
           "Received - Agrees: " & agreedCount & vbCrLf & _
           "Received - Exception: " & exceptionCount & vbCrLf & _
           "No Response: " & noResponseCount & vbCrLf & _
           "Alternative Procedure: " & altCount & vbCrLf & vbCrLf & _
           "Response Rate: " & Format(receivedCount / (lastRow - 1), "0%"), vbInformation

End Sub
```

---

## Test Footings

Verify mathematical accuracy of listings. Assumes a header in row 1, the reported total in the last used row, and **no subtotals** in between (they would be added twice). Numbers stored as text are not summed and will show as a difference.

```vba
Sub TestFootings()
    '================================================
    ' Test Footings - Verify Column Totals
    '================================================

    Dim ws As Worksheet
    Dim lastRow As Long
    Dim lastCol As Long
    Dim col As Long
    Dim reportedTotal As Double
    Dim calculatedTotal As Double
    Dim difference As Double
    Dim results As String

    Set ws = ActiveSheet
    lastRow = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    lastCol = ws.UsedRange.Column + ws.UsedRange.Columns.Count - 1
    If lastRow < 3 Then
        MsgBox "Not enough rows to foot.", vbExclamation
        Exit Sub
    End If

    results = "FOOTING TEST RESULTS" & vbCrLf & String(30, "-") & vbCrLf

    ' Test each numeric column
    For col = 1 To lastCol
        ' IsNumber skips blanks and text in the total row
        If Application.WorksheetFunction.IsNumber(ws.Cells(lastRow, col)) Then
            reportedTotal = ws.Cells(lastRow, col).Value
            calculatedTotal = Application.WorksheetFunction.Sum(ws.Range(ws.Cells(2, col), ws.Cells(lastRow - 1, col)))
            difference = reportedTotal - calculatedTotal

            If Abs(difference) >= 0.005 Then   ' Catches a one-cent difference
                results = results & "Column " & col & ": DIFFERENCE of " & Format(difference, "$#,##0.00") & vbCrLf
                ws.Cells(lastRow, col).Interior.Color = RGB(255, 199, 206)
            Else
                results = results & "Column " & col & ": Footed OK" & vbCrLf
                ws.Cells(lastRow, col).Interior.Color = RGB(198, 239, 206)
            End If
        End If
    Next col

    MsgBox results, vbInformation, "Footing Test"

End Sub

Sub CrossFootTest()
    '================================================
    ' Cross-Foot Test - Verify Row Totals
    '================================================

    Dim ws As Worksheet
    Dim lastRow As Long
    Dim lastCol As Long
    Dim r As Long
    Dim reportedTotal As Double
    Dim calculatedTotal As Double
    Dim errorCount As Long, testedCount As Long

    Set ws = ActiveSheet
    lastRow = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    lastCol = ws.UsedRange.Column + ws.UsedRange.Columns.Count - 1
    If lastCol < 3 Then
        MsgBox "Not enough columns to cross-foot.", vbExclamation
        Exit Sub
    End If

    ' Assumes column A holds labels and the last column contains row totals
    For r = 2 To lastRow
        calculatedTotal = Application.WorksheetFunction.Sum(ws.Range(ws.Cells(r, 2), ws.Cells(r, lastCol - 1)))

        If Application.WorksheetFunction.IsNumber(ws.Cells(r, lastCol)) Then
            reportedTotal = ws.Cells(r, lastCol).Value
            testedCount = testedCount + 1
            If Abs(reportedTotal - calculatedTotal) >= 0.005 Then
                ws.Cells(r, lastCol).Interior.Color = RGB(255, 199, 206)
                errorCount = errorCount + 1
            Else
                ws.Cells(r, lastCol).Interior.Color = RGB(198, 239, 206)
            End If
        ElseIf calculatedTotal <> 0 Then
            ' Amounts on the row but no numeric total
            ws.Cells(r, lastCol).Interior.Color = RGB(255, 199, 206)
            errorCount = errorCount + 1
        End If
    Next r

    If errorCount > 0 Then
        MsgBox errorCount & " cross-footing errors found (highlighted in red).", vbExclamation
    Else
        MsgBox testedCount & " rows tested; all cross-foot.", vbInformation
    End If

End Sub
```

---

## Compare Two Listings

Match items between two populations (e.g., client vs auditor), in both directions. Uses the first two sheets of the workbook that holds the macro: key in column A, amount in column B. Repeated keys are matched one for one, in order.

```vba
Sub CompareTwoListings()
    '================================================
    ' Compare Two Listings
    ' Matches items between two sheets/ranges
    '================================================

    Dim ws1 As Worksheet
    Dim ws2 As Worksheet
    Dim wsResults As Worksheet
    Dim lastRow1 As Long, lastRow2 As Long
    Dim keyCol1 As Long, keyCol2 As Long
    Dim amtCol1 As Long, amtCol2 As Long
    Dim i As Long, j As Long
    Dim resultRow As Long
    Dim matchFound As Boolean
    Dim matchCount As Long, diffCount As Long
    Dim only1Count As Long, only2Count As Long
    Dim used2() As Boolean

    If ThisWorkbook.Worksheets.Count < 2 Then
        MsgBox "Two worksheets are needed.", vbExclamation
        Exit Sub
    End If
    Set ws1 = ThisWorkbook.Worksheets(1)
    Set ws2 = ThisWorkbook.Worksheets(2)

    On Error Resume Next
    Set wsResults = ThisWorkbook.Worksheets("Comparison_Results")
    On Error GoTo 0
    If Not wsResults Is Nothing Then
        MsgBox "Rename or delete the existing Comparison_Results sheet first.", vbExclamation
        Exit Sub
    End If

    ' Create results sheet
    Set wsResults = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
    wsResults.Name = "Comparison_Results"

    keyCol1 = 1: keyCol2 = 1
    amtCol1 = 2: amtCol2 = 2

    lastRow1 = ws1.Cells(ws1.Rows.Count, keyCol1).End(xlUp).Row
    lastRow2 = ws2.Cells(ws2.Rows.Count, keyCol2).End(xlUp).Row
    ReDim used2(1 To lastRow2)   ' Tracks which List 2 rows are already matched

    With wsResults
        .Columns(1).NumberFormat = "@"   ' Keep leading zeros in keys
        .Range("A1").Value = "Key"
        .Range("B1").Value = "List 1 Amount"
        .Range("C1").Value = "List 2 Amount"
        .Range("D1").Value = "Difference"
        .Range("E1").Value = "Status"
        .Range("A1:E1").Font.Bold = True
    End With

    resultRow = 2

    Application.ScreenUpdating = False

    ' Compare List 1 to List 2
    For i = 2 To lastRow1
        matchFound = False

        For j = 2 To lastRow2
            ' Compare as trimmed text so 1001 and "1001 " match
            If Not used2(j) And Trim$(CStr(ws1.Cells(i, keyCol1).Value)) = Trim$(CStr(ws2.Cells(j, keyCol2).Value)) Then
                matchFound = True
                used2(j) = True

                wsResults.Cells(resultRow, 1).Value = ws1.Cells(i, keyCol1).Value
                wsResults.Cells(resultRow, 2).Value = ws1.Cells(i, amtCol1).Value
                wsResults.Cells(resultRow, 3).Value = ws2.Cells(j, amtCol2).Value
                wsResults.Cells(resultRow, 4).Formula = "=B" & resultRow & "-C" & resultRow

                If Abs(ws1.Cells(i, amtCol1).Value - ws2.Cells(j, amtCol2).Value) < 0.005 Then
                    wsResults.Cells(resultRow, 5).Value = "Match"
                    matchCount = matchCount + 1
                Else
                    wsResults.Cells(resultRow, 5).Value = "Difference"
                    wsResults.Cells(resultRow, 5).Interior.Color = RGB(255, 235, 156)
                    diffCount = diffCount + 1
                End If

                resultRow = resultRow + 1
                Exit For
            End If
        Next j

        If Not matchFound Then
            wsResults.Cells(resultRow, 1).Value = ws1.Cells(i, keyCol1).Value
            wsResults.Cells(resultRow, 2).Value = ws1.Cells(i, amtCol1).Value
            wsResults.Cells(resultRow, 5).Value = "In List 1 Only"
            wsResults.Cells(resultRow, 5).Interior.Color = RGB(255, 199, 206)
            only1Count = only1Count + 1
            resultRow = resultRow + 1
        End If
    Next i

    ' List items that are only in List 2
    For j = 2 To lastRow2
        If Not used2(j) Then
            wsResults.Cells(resultRow, 1).Value = ws2.Cells(j, keyCol2).Value
            wsResults.Cells(resultRow, 3).Value = ws2.Cells(j, amtCol2).Value
            wsResults.Cells(resultRow, 5).Value = "In List 2 Only"
            wsResults.Cells(resultRow, 5).Interior.Color = RGB(255, 199, 206)
            only2Count = only2Count + 1
            resultRow = resultRow + 1
        End If
    Next j

    Application.ScreenUpdating = True

    MsgBox "COMPARISON COMPLETE" & vbCrLf & vbCrLf & _
           "Matches: " & matchCount & vbCrLf & _
           "Amount differences: " & diffCount & vbCrLf & _
           "In List 1 only: " & only1Count & vbCrLf & _
           "In List 2 only: " & only2Count, vbInformation

End Sub
```

---

## Age Receivables

Create accounts receivable aging analysis. Days are counted from the date column you choose: use the **invoice date** or the **due date** to match the client's policy. Agree the bucket total to the receivables ledger.

```vba
Sub AgeReceivables()
    '================================================
    ' Age Receivables Analysis
    '================================================

    Dim ws As Worksheet
    Dim lastRow As Long
    Dim i As Long
    Dim invDate As Date
    Dim asOfDate As Date
    Dim daysPast As Long
    Dim dateCol As Long, amtCol As Long, ageCol As Long
    Dim amt As Double
    Dim tot0 As Double, tot31 As Double, tot61 As Double, tot91 As Double
    Dim totFuture As Double, noDateCount As Long, badAmtCount As Long

    Set ws = ActiveSheet

    dateCol = Application.InputBox("DATE column (invoice or due date):", "AR Aging", 2, Type:=1)
    amtCol = Application.InputBox("AMOUNT column:", "AR Aging", 3, Type:=1)
    If dateCol < 1 Or amtCol < 1 Then Exit Sub
    ageCol = ws.UsedRange.Column + ws.UsedRange.Columns.Count

    asOfDate = Application.InputBox("As-of date:", "AR Aging", Date, Type:=1)
    If asOfDate = 0 Then Exit Sub   ' Cancelled

    lastRow = ws.Cells(ws.Rows.Count, dateCol).End(xlUp).Row

    ' Headers
    ws.Cells(1, ageCol).Value = "Days"
    ws.Cells(1, ageCol + 1).Value = "Aging Bucket"
    ws.Cells(1, ageCol).Font.Bold = True
    ws.Cells(1, ageCol + 1).Font.Bold = True

    Application.ScreenUpdating = False

    For i = 2 To lastRow
        If IsDate(ws.Cells(i, dateCol).Value) Then
            invDate = ws.Cells(i, dateCol).Value
            daysPast = DateDiff("d", invDate, asOfDate)
            amt = 0
            If Application.WorksheetFunction.IsNumber(ws.Cells(i, amtCol)) Then
                amt = ws.Cells(i, amtCol).Value
            Else
                badAmtCount = badAmtCount + 1
            End If

            ws.Cells(i, ageCol).Value = daysPast

            Select Case daysPast
                Case Is < 0
                    ws.Cells(i, ageCol + 1).Value = "After as-of date"
                    totFuture = totFuture + amt
                Case 0 To 30
                    ws.Cells(i, ageCol + 1).Value = "0-30"
                    tot0 = tot0 + amt
                    ws.Cells(i, ageCol + 1).Interior.Color = RGB(198, 239, 206)
                Case 31 To 60
                    ws.Cells(i, ageCol + 1).Value = "31-60"
                    tot31 = tot31 + amt
                    ws.Cells(i, ageCol + 1).Interior.Color = RGB(255, 235, 156)
                Case 61 To 90
                    ws.Cells(i, ageCol + 1).Value = "61-90"
                    tot61 = tot61 + amt
                    ws.Cells(i, ageCol + 1).Interior.Color = RGB(255, 199, 206)
                Case Is > 90
                    ws.Cells(i, ageCol + 1).Value = "Over 90"
                    tot91 = tot91 + amt
                    ws.Cells(i, ageCol + 1).Interior.Color = RGB(255, 0, 0)
                    ws.Cells(i, ageCol + 1).Font.Color = RGB(255, 255, 255)
            End Select
        Else
            ws.Cells(i, ageCol + 1).Value = "NO DATE"
            noDateCount = noDateCount + 1
        End If
    Next i

    Application.ScreenUpdating = True

    MsgBox "AGING AS OF " & Format(asOfDate, "mm/dd/yyyy") & vbCrLf & vbCrLf & _
           "0-30: " & Format(tot0, "#,##0.00") & vbCrLf & _
           "31-60: " & Format(tot31, "#,##0.00") & vbCrLf & _
           "61-90: " & Format(tot61, "#,##0.00") & vbCrLf & _
           "Over 90: " & Format(tot91, "#,##0.00") & vbCrLf & _
           "Dated after as-of date: " & Format(totFuture, "#,##0.00") & vbCrLf & _
           "Aged total: " & Format(tot0 + tot31 + tot61 + tot91 + totFuture, "#,##0.00") & vbCrLf & vbCrLf & _
           "Rows without a date (not aged): " & noDateCount & vbCrLf & _
           "Rows without a numeric amount: " & badAmtCount, vbInformation

End Sub
```

---

## Subsequent Receipts Testing

Match year-end receivables to cash received after year-end. Each receipt dollar is used **once** and applied to that customer's invoices in list order.

**Sheets needed:** `AR` with A = Customer, C = Open amount. `Receipts` with A = Customer, B = Amount, C = Receipt date.

This is a screening aid, not audit evidence by itself. Where remittances identify the invoice, match on invoice number instead, and vouch receipts to bank statements and remittance advices.

```vba
Sub SubsequentReceiptsTesting()
    '================================================
    ' Subsequent Receipts Testing
    ' Matches AR items to subsequent cash receipts
    '================================================

    Dim wsAR As Worksheet
    Dim wsReceipts As Worksheet
    Dim lastRowAR As Long, lastRowRec As Long
    Dim i As Long, j As Long
    Dim customer As String
    Dim amount As Double
    Dim collected As Double
    Dim applied As Double
    Dim remaining() As Double    ' Unapplied part of each receipt
    Dim periodEnd As Date
    Dim statusCol As Long

    Set wsAR = ThisWorkbook.Sheets("AR")
    Set wsReceipts = ThisWorkbook.Sheets("Receipts")

    lastRowAR = wsAR.Cells(wsAR.Rows.Count, "A").End(xlUp).Row
    lastRowRec = wsReceipts.Cells(wsReceipts.Rows.Count, "A").End(xlUp).Row

    periodEnd = Application.InputBox("Period end date (only later receipts are used):", "Subsequent Receipts", DateSerial(Year(Date) - 1, 12, 31), Type:=1)
    If periodEnd = 0 Then Exit Sub   ' Cancelled

    ' Load only receipts dated after period end
    ReDim remaining(1 To lastRowRec)
    For j = 2 To lastRowRec
        If IsDate(wsReceipts.Cells(j, 3).Value) And Application.WorksheetFunction.IsNumber(wsReceipts.Cells(j, 2)) Then
            If CDate(wsReceipts.Cells(j, 3).Value) >= periodEnd + 1 Then remaining(j) = wsReceipts.Cells(j, 2).Value
        End If
    Next j

    statusCol = wsAR.UsedRange.Column + wsAR.UsedRange.Columns.Count

    wsAR.Cells(1, statusCol).Value = "Subsequent Collection"
    wsAR.Cells(1, statusCol).Font.Bold = True

    Application.ScreenUpdating = False

    ' For each AR item, search for subsequent receipt
    For i = 2 To lastRowAR
        customer = wsAR.Cells(i, 1).Value
        amount = wsAR.Cells(i, 3).Value
        collected = 0

        For j = 2 To lastRowRec
            If collected >= amount Then Exit For
            If remaining(j) > 0 And wsReceipts.Cells(j, 1).Value = customer Then
                applied = Application.WorksheetFunction.Min(remaining(j), amount - collected)
                collected = collected + applied
                remaining(j) = remaining(j) - applied
            End If
        Next j

        If amount <= 0 Then
            wsAR.Cells(i, statusCol).Value = "Zero/credit - review"
        ElseIf amount - collected < 0.005 Then
            wsAR.Cells(i, statusCol).Value = "Collected 100%"
            wsAR.Cells(i, statusCol).Interior.Color = RGB(198, 239, 206)
        ElseIf collected > 0 Then
            wsAR.Cells(i, statusCol).Value = "Partial: " & Format(collected / amount, "0%")
            wsAR.Cells(i, statusCol).Interior.Color = RGB(255, 235, 156)
        Else
            wsAR.Cells(i, statusCol).Value = "Not Collected"
            wsAR.Cells(i, statusCol).Interior.Color = RGB(255, 199, 206)
        End If
    Next i

    Application.ScreenUpdating = True

    MsgBox "Subsequent receipts testing complete!", vbInformation

End Sub
```

---

## Cutoff Testing

Flag transactions near period end for cutoff testing. The macro flags by the date in the listing; whether each item is in the right period depends on the underlying documents (shipping terms, receiving reports, service dates).

```vba
Sub CutoffTesting()
    '================================================
    ' Cutoff Testing
    ' Identifies transactions near period end
    '================================================

    Dim ws As Worksheet
    Dim lastRow As Long
    Dim i As Long
    Dim transDate As Date
    Dim periodEnd As Date
    Dim daysBefore As Long
    Dim daysAfter As Long
    Dim dateCol As Long
    Dim flagCol As Long
    Dim cutoffWindow As Long

    Set ws = ActiveSheet

    dateCol = Application.InputBox("Transaction DATE column:", "Cutoff Testing", 1, Type:=1)
    If dateCol < 1 Then Exit Sub
    periodEnd = Application.InputBox("Period end date:", "Cutoff Testing", DateSerial(Year(Date) - 1, 12, 31), Type:=1)
    If periodEnd = 0 Then Exit Sub   ' Cancelled
    cutoffWindow = Application.InputBox("Days before/after to flag:", "Cutoff Testing", 5, Type:=1)

    lastRow = ws.Cells(ws.Rows.Count, dateCol).End(xlUp).Row
    flagCol = ws.UsedRange.Column + ws.UsedRange.Columns.Count

    ws.Cells(1, flagCol).Value = "Cutoff Flag"
    ws.Cells(1, flagCol).Font.Bold = True

    Application.ScreenUpdating = False

    For i = 2 To lastRow
        If IsDate(ws.Cells(i, dateCol).Value) Then
            transDate = ws.Cells(i, dateCol).Value
            daysAfter = DateDiff("d", periodEnd, transDate)
            daysBefore = -daysAfter

            If daysBefore >= 0 And daysBefore <= cutoffWindow Then
                ws.Cells(i, flagCol).Value = "Before (" & daysBefore & " days)"
                ws.Cells(i, flagCol).Interior.Color = RGB(255, 235, 156)
            ElseIf daysAfter > 0 And daysAfter <= cutoffWindow Then
                ws.Cells(i, flagCol).Value = "After (" & daysAfter & " days)"
                ws.Cells(i, flagCol).Interior.Color = RGB(255, 199, 206)
            End If
        End If
    Next i

    Application.ScreenUpdating = True

    MsgBox "Cutoff testing complete!" & vbCrLf & "Items within " & cutoffWindow & " days of " & Format(periodEnd, "mm/dd/yyyy") & " are flagged.", vbInformation

End Sub
```

---

## Audit Sampling Quick Reference

| Sample Type | When to Use |
|-------------|-------------|
| **Random** | General testing, no dollar weighting needed |
| **MUS/PPS** | Substantive tests for overstatement; larger items are more likely to be selected |
| **Stratified** | Different risk levels in population |
| **Systematic** | Every *n*th item from a random start; check that the list has no repeating pattern |
| **Haphazard** | Nonstatistical selection without conscious bias; not valid for statistical sampling |
| **Block** | A run of consecutive items, such as one week; rarely supports a conclusion about the whole population |

---

[⬅️ Back to VBA Macros](../README.md) | [🏠 Back to Home](../../README.md)
