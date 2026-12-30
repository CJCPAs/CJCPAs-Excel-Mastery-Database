# Data Import & Cleanup VBA Macros

*Educational only, provided "as is." Not professional advice. Back up your file before you run a macro. See the [full disclaimer](../../README.md#important-disclaimer).*

> **There's a VBA for That!** - Import, clean, and transform data with one click

---

## Quick Reference

| Macro | What It Does |
|-------|--------------|
| [ImportCSVFile](#import-csv-file) | Import a CSV file into a new sheet |
| [ImportMultipleFiles](#import-multiple-files) | Combine multiple files into one sheet |
| [RemoveDuplicates](#remove-duplicates) | Delete duplicate rows |
| [TrimAllCells](#trim-all-cells) | Remove extra spaces from all cells |
| [CleanAllText](#clean-all-text) | Remove non-printable characters |
| [SplitTextToColumns](#split-text-to-columns) | Parse delimited text into columns |
| [CombineColumns](#combine-columns) | Merge text from multiple columns |
| [RemoveBlankRows](#remove-blank-rows) | Delete all empty rows |
| [ConvertTextToNumbers](#convert-text-to-numbers) | Fix "numbers stored as text" |
| [StandardizeNames](#standardize-names) | Proper case for names |
| [ExtractNumbersFromText](#extract-numbers-from-text) | Pull the digits out of mixed text |
| [FindAndReplaceAllSheets](#find-and-replace-all-sheets) | Find/replace across all sheets |

**Before you use these:** work on a copy. Changes made by a macro usually cannot be undone with Ctrl+Z, and several of these delete rows or overwrite cells. Clear any filters first (**Data → Clear**). Compare row counts and control totals before and after. The import and find/replace macros write to the workbook that **contains the code**; the others act on the active sheet. File dialogs need Excel for Windows.

---

## Shared Helpers

Paste this block **once**, at the top of a new module, and add the macros you need below it. Most of them use it.

```vba
Option Explicit

Function LastRowIn(ByVal rng As Range) As Long
    ' Last worksheet row holding anything in rng (0 if empty)
    Dim f As Range
    Set f = rng.Find(What:="*", After:=rng.Cells(1, 1), LookIn:=xlFormulas, _
                     LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:=xlPrevious)
    If Not f Is Nothing Then LastRowIn = f.Row
End Function

Function TextCells() As Range
    ' Typed text in the selection (or the used range if one cell is selected).
    ' Formulas, numbers and dates are left out, so they are never overwritten.
    Dim rng As Range
    If TypeName(Selection) <> "Range" Then Exit Function
    If Selection.CountLarge > 1 Then
        Set rng = Selection
    Else
        Set rng = ActiveSheet.UsedRange
    End If
    On Error Resume Next   ' SpecialCells raises an error when nothing is found
    Set TextCells = rng.SpecialCells(xlCellTypeConstants, xlTextValues)
    On Error GoTo 0
End Function

Sub PutText(ByVal cell As Range, ByVal s As String)
    ' Write text without letting Excel turn it into a number, date or formula
    If s = "" Then
        cell.ClearContents
    ElseIf cell.NumberFormat <> "@" And (IsNumeric(s) Or IsDate(s) Or s Like "[=+@-]*") Then
        cell.Value = "'" & s
    Else
        cell.Value = s
    End If
End Sub

Function FreeSheetName(ByVal wb As Workbook, ByVal baseName As String) As String
    ' Valid, unused sheet name of 31 characters or fewer
    Dim bad As Variant, n As Long, candidate As String, sh As Object
    For Each bad In Array("[", "]", ":", "*", "?", "/", "\", "'")
        baseName = Replace(baseName, bad, "_")
    Next bad
    If baseName = "" Then baseName = "Import"
    candidate = Left(baseName, 31)
    n = 1
    Do
        Set sh = Nothing
        On Error Resume Next
        Set sh = wb.Sheets(candidate)
        On Error GoTo 0
        If sh Is Nothing Then Exit Do
        n = n + 1
        candidate = Left(baseName, 26) & "_" & n
    Loop
    FreeSheetName = candidate
End Function
```

---

## Import CSV File

Import a single CSV file into a new worksheet.

**Caution:** opening a CSV this way lets Excel convert the data. Leading zeros are dropped (`00123` → `123`), numbers over 15 digits lose their last digits, and values such as `1-2` become dates. If the file has ZIP codes, account numbers or IDs, import it with **Data → From Text/CSV** and set those columns to **Text** instead.

```vba
Sub ImportCSVFile()
    '================================================
    ' Import CSV File to New Sheet
    ' Usage: Run macro, select CSV file, imports to new sheet
    '================================================

    Dim fd As FileDialog
    Dim filePath As String
    Dim baseName As String
    Dim wsNew As Worksheet
    Dim wb As Workbook

    ' Create file dialog
    Set fd = Application.FileDialog(msoFileDialogFilePicker)

    With fd
        .Title = "Select CSV File to Import"
        .Filters.Clear
        .Filters.Add "CSV Files", "*.csv"
        .Filters.Add "Text Files", "*.txt"
        .Filters.Add "All Files", "*.*"
        .AllowMultiSelect = False

        If .Show = -1 Then
            filePath = .SelectedItems(1)
        Else
            Exit Sub  ' User cancelled
        End If
    End With

    ' Turn off screen updating
    Application.ScreenUpdating = False

    ' Open the CSV file
    Set wb = Workbooks.Open(filePath)

    ' Copy to this workbook
    wb.Sheets(1).Copy After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count)
    Set wsNew = ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count)

    ' Close the CSV without saving
    wb.Close SaveChanges:=False

    ' Rename the new sheet
    baseName = Dir(filePath)
    If InStrRev(baseName, ".") > 1 Then baseName = Left(baseName, InStrRev(baseName, ".") - 1)
    wsNew.Name = FreeSheetName(ThisWorkbook, baseName)

    Application.ScreenUpdating = True

    MsgBox "Imported: " & filePath, vbInformation

End Sub
```

---

## Import Multiple Files

Combine multiple CSV/Excel files into one master sheet.

Columns are combined **by position**, not by name, so every file needs the same column order and a header above every data column. The macro warns when headers differ. For CSV files, the conversion caution above applies.

```vba
Sub ImportMultipleFiles()
    '================================================
    ' Import Multiple Files into One Sheet
    ' Usage: Select multiple files, combines all into one sheet
    ' Reads the FIRST sheet of each file; header must be in row 1
    '================================================

    Dim fd As FileDialog
    Dim filePath As Variant
    Dim wsMaster As Worksheet
    Dim wbSource As Workbook
    Dim wsSource As Worksheet
    Dim nextRow As Long
    Dim firstRow As Long
    Dim lastRowSource As Long
    Dim lastColSource As Long
    Dim fileCount As Long
    Dim c As Long
    Dim warnings As String
    Dim oldSecurity As MsoAutomationSecurity
    Dim errText As String

    ' File dialog for multiple selection
    Set fd = Application.FileDialog(msoFileDialogFilePicker)
    With fd
        .Title = "Select Files to Combine"
        .Filters.Clear
        .Filters.Add "Excel & CSV", "*.xlsx;*.xls;*.csv"
        .AllowMultiSelect = True
        If .Show <> -1 Then Exit Sub  ' User cancelled
    End With

    ' Create master sheet only after files are chosen
    Set wsMaster = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
    wsMaster.Name = FreeSheetName(ThisWorkbook, "Combined_Data")
    nextRow = 1

    oldSecurity = Application.AutomationSecurity
    On Error GoTo CleanUp
    Application.ScreenUpdating = False
    ' Files opened by code can otherwise run their own macros
    Application.AutomationSecurity = msoAutomationSecurityForceDisable

    For Each filePath In fd.SelectedItems
        Set wbSource = Workbooks.Open(Filename:=filePath, UpdateLinks:=0, ReadOnly:=True)
        Set wsSource = wbSource.Worksheets(1)

        ' Last row in ANY column, so rows with a blank column A are kept
        lastRowSource = LastRowIn(wsSource.Cells)
        lastColSource = wsSource.Cells(1, wsSource.Columns.Count).End(xlToLeft).Column

        ' Header comes from the first file only
        firstRow = IIf(nextRow = 1, 1, 2)

        If firstRow = 2 Then
            For c = 1 To Application.WorksheetFunction.Max(lastColSource, wsMaster.Cells(1, wsMaster.Columns.Count).End(xlToLeft).Column)
                If wsSource.Cells(1, c).Text <> wsMaster.Cells(1, c).Text Then
                    warnings = warnings & vbCrLf & wbSource.Name & ": header differs in column " & c
                    Exit For
                End If
            Next c
        End If

        If lastRowSource >= firstRow Then
            wsSource.Range(wsSource.Cells(firstRow, 1), wsSource.Cells(lastRowSource, lastColSource)).Copy
            ' Values only, so formulas do not point back to closed files
            wsMaster.Cells(nextRow, 1).PasteSpecial Paste:=xlPasteValuesAndNumberFormats
            Application.CutCopyMode = False
            nextRow = nextRow + lastRowSource - firstRow + 1
        Else
            warnings = warnings & vbCrLf & wbSource.Name & ": no data rows"
        End If

        wbSource.Close SaveChanges:=False
        Set wbSource = Nothing
        fileCount = fileCount + 1
    Next filePath

CleanUp:
    If Err.Number <> 0 Then errText = Err.Description
    On Error Resume Next
    If Not wbSource Is Nothing Then wbSource.Close SaveChanges:=False
    Application.AutomationSecurity = oldSecurity
    Application.CutCopyMode = False
    Application.ScreenUpdating = True
    On Error GoTo 0

    If errText <> "" Then
        MsgBox "Stopped after " & fileCount & " files; the sheet is incomplete." & vbCrLf & errText, vbCritical
    ElseIf warnings <> "" Then
        MsgBox fileCount & " files combined. Check these:" & warnings, vbExclamation
    Else
        MsgBox fileCount & " files combined; " & Application.WorksheetFunction.Max(nextRow - 2, 0) & " data rows.", vbInformation
    End If

End Sub
```

---

## Remove Duplicates

Delete duplicate rows based on all columns or one column.

The first row of each duplicate set is kept. Rows that match can still be separate, valid transactions (two equal payments on one day), so review them first. Select **all** columns of the data: cells outside the selection do not move and would no longer line up.

```vba
Sub RemoveDuplicates()
    '================================================
    ' Remove Duplicate Rows
    ' Usage: Select data range (with header row) first, then run
    '================================================

    Dim rng As Range
    Dim keyCol As Variant
    Dim before As Long

    If TypeName(Selection) <> "Range" Then Exit Sub
    Set rng = Selection
    If rng.Areas.Count > 1 Or rng.Rows.Count < 2 Then
        MsgBox "Please select one data range, including its header row.", vbExclamation
        Exit Sub
    End If

    keyCol = Application.InputBox("Compare which column of the selection?" & vbCrLf & _
                                  "1 = first column, 2 = second..., 0 = all columns", _
                                  "Remove Duplicates", 0, Type:=1)
    If VarType(keyCol) = vbBoolean Then Exit Sub   ' Cancelled
    If keyCol < 0 Or keyCol > rng.Columns.Count Then Exit Sub

    If MsgBox("This permanently deletes rows. Continue?", vbYesNo + vbExclamation) <> vbYes Then Exit Sub

    before = LastRowIn(rng)
    If keyCol = 0 Then
        DedupeAllColumns rng
    Else
        rng.RemoveDuplicates Columns:=CLng(keyCol), Header:=xlYes
    End If

    MsgBox "Removed " & (before - LastRowIn(rng)) & " duplicate rows.", vbInformation

End Sub

Sub RemoveDuplicatesAllColumns()
    '================================================
    ' Remove Duplicates Based on ALL Columns of the active sheet
    '================================================

    Dim rng As Range
    Dim before As Long

    Set rng = ActiveSheet.UsedRange
    If MsgBox("This permanently deletes rows on " & ActiveSheet.Name & ". Continue?", vbYesNo + vbExclamation) <> vbYes Then Exit Sub

    before = LastRowIn(rng)
    DedupeAllColumns rng

    MsgBox "Removed " & (before - LastRowIn(rng)) & " duplicate rows.", vbInformation

End Sub

Private Sub DedupeAllColumns(ByVal rng As Range)
    Dim colArray() As Variant
    Dim i As Long

    ' Excel expects a zero-based Variant array of column numbers
    ReDim colArray(0 To rng.Columns.Count - 1)
    For i = 0 To rng.Columns.Count - 1
        colArray(i) = i + 1
    Next i

    ' The parentheses around colArray are required
    rng.RemoveDuplicates Columns:=(colArray), Header:=xlYes
End Sub
```

---

## Trim All Cells

Remove leading, trailing, and extra spaces from all cells.

```vba
Sub TrimAllCells()
    '================================================
    ' Trim All Cells in Selection or Used Range
    ' Removes leading, trailing, and double spaces
    '================================================

    Dim rng As Range
    Dim cell As Range
    Dim newVal As String
    Dim trimCount As Long

    Set rng = TextCells()
    If rng Is Nothing Then
        MsgBox "No text found.", vbInformation
        Exit Sub
    End If

    Application.ScreenUpdating = False

    For Each cell In rng
        ' Character 160 is the non-breaking space common in web data
        newVal = Application.WorksheetFunction.Trim(Replace(cell.Value, ChrW(160), " "))
        If cell.Value <> newVal Then
            PutText cell, newVal
            trimCount = trimCount + 1
        End If
    Next cell

    Application.ScreenUpdating = True

    MsgBox "Trimmed " & trimCount & " cells.", vbInformation

End Sub
```

---

## Clean All Text

Remove non-printable characters from cells.

```vba
Sub CleanAllText()
    '================================================
    ' Clean Non-Printable Characters
    ' Removes CHAR(1) through CHAR(31). Tabs and line breaks
    ' are in that group, so they become spaces first.
    '================================================

    Dim rng As Range
    Dim cell As Range
    Dim cleanCount As Long
    Dim newVal As String

    Set rng = TextCells()
    If rng Is Nothing Then
        MsgBox "No text found.", vbInformation
        Exit Sub
    End If

    Application.ScreenUpdating = False

    For Each cell In rng
        newVal = Replace(Replace(Replace(cell.Value, vbCr, " "), vbLf, " "), vbTab, " ")
        newVal = Application.WorksheetFunction.Clean(Replace(newVal, ChrW(160), " "))
        newVal = Application.WorksheetFunction.Trim(newVal)

        If cell.Value <> newVal Then
            PutText cell, newVal
            cleanCount = cleanCount + 1
        End If
    Next cell

    Application.ScreenUpdating = True

    MsgBox "Cleaned " & cleanCount & " cells.", vbInformation

End Sub
```

---

## Split Text to Columns

Parse delimited text into multiple columns.

```vba
Sub SplitTextToColumns()
    '================================================
    ' Split Text to Columns
    ' Usage: Select the column to split
    '================================================

    Dim rng As Range
    Dim cell As Range
    Dim delimiter As String
    Dim parts As Long, maxParts As Long, i As Long
    Dim info() As Variant
    Dim colType As Long

    If TypeName(Selection) <> "Range" Then Exit Sub
    If Selection.Columns.Count > 1 Or Selection.Areas.Count > 1 Then
        MsgBox "Select a single column.", vbExclamation
        Exit Sub
    End If
    Set rng = Intersect(Selection, ActiveSheet.UsedRange)
    If rng Is Nothing Then Exit Sub

    ' Ask for delimiter
    delimiter = InputBox("Enter delimiter:" & vbCrLf & _
                         "(comma, semicolon, tab, space, pipe, or one character)", _
                         "Text to Columns", "comma")

    If delimiter = "" Then Exit Sub

    ' Convert delimiter text to actual character
    Select Case LCase(delimiter)
        Case "comma": delimiter = ","
        Case "semicolon": delimiter = ";"
        Case "tab": delimiter = vbTab
        Case "space": delimiter = " "
        Case "pipe": delimiter = "|"
    End Select
    If Len(delimiter) <> 1 Then
        MsgBox "Delimiter not recognized.", vbExclamation
        Exit Sub
    End If

    ' How many columns are needed? (delimiters inside quotes make this an upper limit)
    maxParts = 1
    For Each cell In rng
        parts = UBound(Split(cell.Text, delimiter)) + 1
        If parts > maxParts Then maxParts = parts
    Next cell
    If maxParts = 1 Then
        MsgBox "Delimiter not found.", vbInformation
        Exit Sub
    End If

    If Application.WorksheetFunction.CountA(rng.Offset(0, 1).Resize(, maxParts - 1)) > 0 Then
        If MsgBox("The " & (maxParts - 1) & " columns to the right contain data that may be overwritten. Continue?", _
                  vbYesNo + vbExclamation) <> vbYes Then Exit Sub
    End If

    ' Text keeps leading zeros and long numbers; General converts numbers and dates
    If MsgBox("Keep all results as text (protects leading zeros)?", vbYesNo + vbQuestion) = vbYes Then
        colType = xlTextFormat
    Else
        colType = xlGeneralFormat
    End If
    ReDim info(0 To maxParts - 1)
    For i = 0 To maxParts - 1
        info(i) = Array(i + 1, colType)
    Next i

    ' Text to columns (every delimiter is set because Excel remembers the last ones used)
    rng.TextToColumns _
        Destination:=rng.Cells(1, 1), _
        DataType:=xlDelimited, _
        TextQualifier:=xlTextQualifierDoubleQuote, _
        ConsecutiveDelimiter:=False, _
        Tab:=(delimiter = vbTab), Semicolon:=False, Comma:=False, Space:=False, _
        Other:=(delimiter <> vbTab), OtherChar:=delimiter, _
        FieldInfo:=info

    MsgBox "Split complete!", vbInformation

End Sub
```

---

## Combine Columns

Merge text from multiple columns into one.

```vba
Sub CombineColumns()
    '================================================
    ' Combine Multiple Columns into One
    ' Usage: Select columns to combine, result goes in next column
    '================================================

    Dim rng As Range
    Dim dest As Range
    Dim r As Long
    Dim col As Long
    Dim result As String
    Dim delimiter As String

    If TypeName(Selection) <> "Range" Then Exit Sub
    Set rng = Intersect(Selection, ActiveSheet.UsedRange)
    If rng Is Nothing Then Exit Sub
    If rng.Areas.Count > 1 Then
        MsgBox "Select one block of adjacent columns.", vbExclamation
        Exit Sub
    End If

    Set dest = rng.Columns(rng.Columns.Count).Offset(0, 1)
    If Application.WorksheetFunction.CountA(dest) > 0 Then
        MsgBox "Column " & dest.Column & " is not empty. Insert a blank column first.", vbExclamation
        Exit Sub
    End If

    ' Ask for delimiter
    delimiter = InputBox("Enter separator between values:", "Combine Columns", " ")
    If StrPtr(delimiter) = 0 Then Exit Sub   ' Cancelled (an empty separator is allowed)

    Application.ScreenUpdating = False

    For r = 1 To rng.Rows.Count
        result = ""
        For col = 1 To rng.Columns.Count
            ' .Text uses the displayed value, so dates and amounts keep their format.
            ' Widen columns that show ##### first.
            If rng.Cells(r, col).Text <> "" Then
                If result <> "" Then result = result & delimiter
                result = result & rng.Cells(r, col).Text
            End If
        Next col
        PutText dest.Cells(r, 1), result
    Next r

    Application.ScreenUpdating = True

    MsgBox "Combined into column " & dest.Column, vbInformation

End Sub
```

---

## Remove Blank Rows

Delete all empty rows in the data range.

```vba
Sub RemoveBlankRows()
    '================================================
    ' Remove All Blank Rows
    '================================================

    Dim ws As Worksheet
    Dim i As Long
    Dim deleteCount As Long

    Set ws = ActiveSheet
    Application.ScreenUpdating = False

    ' Loop backwards to avoid skipping rows
    For i = LastRowIn(ws.Cells) To 1 Step -1
        If Application.WorksheetFunction.CountA(ws.Rows(i)) = 0 Then
            ws.Rows(i).Delete
            deleteCount = deleteCount + 1
        End If
    Next i

    Application.ScreenUpdating = True

    MsgBox "Deleted " & deleteCount & " blank rows.", vbInformation

End Sub

Sub RemoveRowsWithBlankInColumnA()
    '================================================
    ' Remove Rows Where Column A is Blank
    ' CAUTION: deletes the WHOLE row even if other columns hold amounts
    '================================================

    Dim ws As Worksheet
    Dim i As Long
    Dim deleteCount As Long

    Set ws = ActiveSheet
    If MsgBox("Delete every row with a blank in column A, including any amounts in other columns?", _
              vbYesNo + vbExclamation) <> vbYes Then Exit Sub

    Application.ScreenUpdating = False

    For i = LastRowIn(ws.Cells) To 2 Step -1  ' Start at 2 to skip header
        If ws.Cells(i, 1).Text = "" Then
            ws.Rows(i).Delete
            deleteCount = deleteCount + 1
        End If
    Next i

    Application.ScreenUpdating = True

    MsgBox "Deleted " & deleteCount & " rows.", vbInformation

End Sub
```

---

## Convert Text to Numbers

Fix numbers that are stored as text (green triangle warning).

Compare a control total afterward. Text such as `(500.00)` becomes -500.

```vba
Sub ConvertTextToNumbers()
    '================================================
    ' Convert Text to Numbers
    ' Fixes "Number Stored as Text" errors
    ' Leaves likely IDs alone: leading zeros, letters, over 15 digits
    '================================================

    Dim rng As Range
    Dim cell As Range
    Dim s As String, digits As String
    Dim looksLikeId As Boolean
    Dim i As Long
    Dim convertCount As Long, skipCount As Long

    Set rng = TextCells()
    If rng Is Nothing Then
        MsgBox "No text found.", vbInformation
        Exit Sub
    End If

    Application.ScreenUpdating = False

    For Each cell In rng
        s = Trim(Replace(cell.Value, ChrW(160), " "))
        If IsNumeric(s) Then
            digits = ""
            For i = 1 To Len(s)
                If Mid(s, i, 1) Like "[0-9]" Then digits = digits & Mid(s, i, 1)
            Next i

            looksLikeId = (s Like "*[A-Za-z&]*") Or (Len(digits) > 15)
            If digits Like "0[0-9]*" And InStr(s, ".") = 0 Then looksLikeId = True   ' 007 yes, 0.75 no

            If looksLikeId Then
                skipCount = skipCount + 1
            Else
                If cell.NumberFormat = "@" Then cell.NumberFormat = "General"
                cell.Value = CDbl(s)
                convertCount = convertCount + 1
            End If
        End If
    Next cell

    Application.ScreenUpdating = True

    MsgBox "Converted " & convertCount & " cells to numbers." & vbCrLf & _
           "Left as text (possible IDs): " & skipCount, vbInformation

End Sub

Sub ConvertTextToNumbersAlt()
    '================================================
    ' Alternative: Paste Special Multiply Method
    ' No ID protection: select ONLY amount columns
    ' (it drops leading zeros and can turn text such as 1-2 into a date number)
    '================================================

    Dim rng As Range
    Dim area As Range
    Dim cell As Range
    Dim tempCell As Range

    Set rng = TextCells()   ' Skips blanks, which would otherwise become 0
    If rng Is Nothing Then Exit Sub

    For Each cell In rng
        If cell.NumberFormat = "@" Then cell.NumberFormat = "General"
    Next cell

    ' Put 1 in a temporary cell beyond the used range
    With ActiveSheet.UsedRange
        Set tempCell = ActiveSheet.Cells(1, .Column + .Columns.Count + 1)
    End With
    tempCell.Value = 1

    ' Copy and paste special multiply
    For Each area In rng.Areas
        tempCell.Copy
        area.PasteSpecial Paste:=xlPasteValues, Operation:=xlPasteSpecialOperationMultiply
    Next area
    Application.CutCopyMode = False

    ' Clear temp cell
    tempCell.Clear

    MsgBox "Conversion complete!", vbInformation

End Sub
```

---

## Standardize Names

Convert names to proper case (Title Case).

Review the results: proper case is wrong for some names (O'Brien is fine, but "deVries" and "IBM" are not). Do not run it on legal names that must match a tax or bank record exactly. Select only the name column first.

```vba
Sub StandardizeNames()
    '================================================
    ' Standardize Names to Proper Case
    ' "JOHN SMITH" or "john smith" becomes "John Smith"
    '================================================

    Dim rng As Range
    Dim cell As Range
    Dim fixCount As Long

    Set rng = TextCells()
    If rng Is Nothing Then Exit Sub

    Application.ScreenUpdating = False

    For Each cell In rng
        PutText cell, Application.WorksheetFunction.Proper(cell.Value)
        fixCount = fixCount + 1
    Next cell

    Application.ScreenUpdating = True

    MsgBox "Standardized " & fixCount & " names.", vbInformation

End Sub

Sub StandardizeNamesAdvanced()
    '================================================
    ' Advanced Name Standardization
    ' Handles LLC, Inc., II, III, McDonald, etc.
    ' Works word by word, so "Income" and "Ivan" are not changed
    '================================================

    Dim rng As Range
    Dim cell As Range
    Dim words() As String
    Dim i As Long

    Set rng = TextCells()
    If rng Is Nothing Then Exit Sub

    Application.ScreenUpdating = False

    For Each cell In rng
        words = Split(Application.WorksheetFunction.Proper(cell.Value), " ")

        For i = LBound(words) To UBound(words)
            Select Case UCase(words(i))
                Case "LLC", "LLP", "PLLC", "II", "III", "IV", "CPA", "PO", "USA"
                    words(i) = UCase(words(i))
                Case "INC": words(i) = "Inc."
                Case "CORP": words(i) = "Corp."
                Case Else
                    If Len(words(i)) > 3 And Left(words(i), 2) = "Mc" Then
                        words(i) = "Mc" & UCase(Mid(words(i), 3, 1)) & Mid(words(i), 4)
                    End If
            End Select
        Next i

        PutText cell, Join(words, " ")
    Next cell

    Application.ScreenUpdating = True

    MsgBox "Names standardized!", vbInformation

End Sub
```

---

## Extract Numbers from Text

Pull the digits from cells containing mixed text and numbers.

```vba
Sub ExtractNumbersFromText()
    '================================================
    ' Extract Numbers from Text
    ' "Invoice #12345" becomes "12345"
    ' Keeps digits only and joins them: "Unit 5, Bldg 12" becomes "512".
    ' Not for amounts: decimal points and minus signs are dropped.
    '================================================

    ExtractCharacters True

End Sub

Sub ExtractTextOnly()
    '================================================
    ' Extract Text Only (Remove Numbers)
    '================================================

    ExtractCharacters False

End Sub

Private Sub ExtractCharacters(ByVal keepDigits As Boolean)
    Dim rng As Range
    Dim cell As Range
    Dim dest As Range
    Dim i As Long
    Dim char As String
    Dim source As String
    Dim result As String

    If TypeName(Selection) <> "Range" Then Exit Sub
    If Selection.Columns.Count > 1 Or Selection.Areas.Count > 1 Then
        MsgBox "Select a single column.", vbExclamation
        Exit Sub
    End If
    Set rng = Intersect(Selection, ActiveSheet.UsedRange)
    If rng Is Nothing Then Exit Sub

    Set dest = rng.Offset(0, 1)
    If Application.WorksheetFunction.CountA(dest) > 0 Then
        MsgBox "Column " & dest.Column & " is not empty. Insert a blank column first.", vbExclamation
        Exit Sub
    End If

    Application.ScreenUpdating = False
    dest.NumberFormat = "@"   ' Text format keeps leading zeros

    For Each cell In rng
        result = ""
        If Not IsError(cell.Value) Then
            source = CStr(cell.Value)
            For i = 1 To Len(source)
                char = Mid(source, i, 1)
                If (char Like "[0-9]") = keepDigits Then result = result & char
            Next i
        End If

        ' Put result in next column
        If result <> "" Then dest.Cells(cell.Row - rng.Row + 1, 1).Value = Trim(result)
    Next cell

    Application.ScreenUpdating = True

    MsgBox "Results are in column " & dest.Column, vbInformation

End Sub
```

---

## Find and Replace All Sheets

Find and replace text across all worksheets in workbook.

It matches **part** of a cell, so replacing `10` also changes `2010` and a formula that refers to `A10`. `*` and `?` act as wildcards; type `~*` or `~?` for the character itself.

```vba
Sub FindAndReplaceAllSheets()
    '================================================
    ' Find and Replace Across ALL Worksheets
    '================================================

    Dim ws As Worksheet
    Dim findText As Variant
    Dim replaceText As Variant

    ' Application.InputBox returns False on Cancel, so Cancel is not
    ' mistaken for "replace with nothing"
    findText = Application.InputBox("Find what:", "Find and Replace", Type:=2)
    If VarType(findText) = vbBoolean Then Exit Sub
    If findText = "" Then Exit Sub

    replaceText = Application.InputBox("Replace with (leave empty to delete the text):", "Find and Replace", "", Type:=2)
    If VarType(replaceText) = vbBoolean Then Exit Sub

    If MsgBox("Replace """ & findText & """ with """ & replaceText & """ on all " & _
              ThisWorkbook.Worksheets.Count & " sheets, including inside formulas?" & vbCrLf & _
              "This cannot be undone.", vbYesNo + vbExclamation) <> vbYes Then Exit Sub

    On Error GoTo CleanUp   ' For example, a protected sheet
    Application.ScreenUpdating = False

    For Each ws In ThisWorkbook.Worksheets
        ws.Cells.Replace What:=findText, _
                        Replacement:=replaceText, _
                        LookAt:=xlPart, _
                        SearchOrder:=xlByRows, _
                        MatchCase:=False, _
                        SearchFormat:=False, _
                        ReplaceFormat:=False
    Next ws

CleanUp:
    Application.ScreenUpdating = True
    If Err.Number <> 0 Then
        MsgBox "Stopped at sheet " & ws.Name & ": " & Err.Description, vbCritical
    Else
        MsgBox "Find and replace complete across all sheets!", vbInformation
    End If

End Sub
```

---

## Bonus: Import from Clipboard

Paste and parse clipboard data that's tab or comma delimited.

```vba
Sub ImportFromClipboard()
    '================================================
    ' Import and Parse Clipboard Data
    ' CAUTION: overwrites cells from the active cell down and right
    '================================================

    ActiveCell.Select

    ' Paste from clipboard
    On Error Resume Next
    ActiveSheet.Paste
    If Err.Number <> 0 Then
        MsgBox "Nothing to paste.", vbExclamation
        Exit Sub
    End If
    On Error GoTo 0

    ' Tab-delimited data is already in columns after the paste
    If Selection.Columns.Count > 1 Then Exit Sub

    ' Offer to split if single column. An unquoted 1,234 would also be split.
    If MsgBox("Split at commas?", vbYesNo, "Text to Columns") = vbYes Then
        Selection.TextToColumns Destination:=Selection.Cells(1, 1), _
            DataType:=xlDelimited, _
            TextQualifier:=xlTextQualifierDoubleQuote, _
            ConsecutiveDelimiter:=False, _
            Tab:=False, Semicolon:=False, Comma:=True, Space:=False, Other:=False
    End If

End Sub
```

---

## Best Practices for Data Import

| Practice | Why |
|----------|-----|
| **Always backup first** | Run macro on a copy, not the original |
| **Check row counts and totals** | Verify before/after counts and control totals match expectations |
| **Validate data types** | Numbers are numbers, dates are dates |
| **Review for blanks** | Unexpected blanks can break formulas |
| **Document source** | Note where data came from |

---

[⬅️ Back to VBA Macros](../README.md) | [🏠 Back to Home](../../README.md)
