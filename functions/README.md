# Functions Reference

*Educational only, provided "as is." Not professional advice. See the [full disclaimer](../README.md#important-disclaimer).*

> **Browse Excel functions by category**

Know the function's name? Use the [A-Z index](../13-Quick-Reference/Functions-A-Z.md) (517 functions). Know only the task? Use the [Solutions Library](../solutions/README.md).

---

## Categories

| Category | Use It To | Functions With Their Own Page |
|----------|-----------|-------------------------------|
| [**Math & Trig**](./math-trig/README.md) | Add, round, and total by condition | [SUM](./math-trig/SUM.md), [SUMIF](./math-trig/SUMIF.md), [SUMIFS](./math-trig/SUMIFS.md), [SUMPRODUCT](./math-trig/SUMPRODUCT.md), [ROUND](./math-trig/ROUND.md), [AVERAGE](./math-trig/AVERAGE.md), [COUNT](./math-trig/COUNT.md) |
| [**Lookup & Reference**](./lookup-reference/README.md) | Find a value in another table | [XLOOKUP](./lookup-reference/XLOOKUP.md), [VLOOKUP](./lookup-reference/VLOOKUP.md), [INDEX](./lookup-reference/INDEX.md), [MATCH](./lookup-reference/MATCH.md), [FILTER](./lookup-reference/FILTER.md) |
| [**Logical**](./logical/README.md) | Test conditions and handle errors | [IF](./logical/IF.md), [IFERROR](./logical/IFERROR.md) |
| [**Text**](./text/README.md) | Split, join, and clean text | |
| [**Date & Time**](./date-time/README.md) | Due dates, aging, and period ends | |
| [**Statistical**](./statistical/README.md) | Counts, averages, ranks, and distributions | |
| [**Financial**](./financial/README.md) | Loans, NPV and IRR, depreciation | |
| [**Dynamic Arrays**](./arrays/README.md) | Sort, filter, and deduplicate with one formula | |
| [**Information**](./information/README.md) | Test what a cell contains | |
| [**Database**](./database/README.md) | Total a list using a criteria range | |
| [**Engineering**](./engineering/README.md) | Convert units and number bases | |
| [**Cube**](./cube/README.md) | Pull values from a Data Model or OLAP cube | |
| [**Web**](./web/README.md) | Encode URLs and read XML | |

AVERAGE and COUNT sit under Math & Trig here for convenience. Excel's own Formulas tab lists them as statistical functions.

---

## Longer Category Guides

This folder is the quick version: one-line descriptions and short examples. For six categories, `01-Functions` has a longer guide with syntax, parameters, and worked examples for each function:

[Math & Trigonometry](../01-Functions/Math-Trigonometry/README.md) &bull; [Lookup & Reference](../01-Functions/Lookup-Reference/README.md) &bull; [Logical](../01-Functions/Logical/README.md) &bull; [Text](../01-Functions/Text/README.md) &bull; [Date & Time](../01-Functions/Date-Time/README.md) &bull; [Statistical](../01-Functions/Statistical/README.md)

---

## Before You Use a Newer Function

A file that uses a function the recipient's Excel does not have shows `#NAME?` there once it recalculates. Check the version first:

| Works In | Examples |
|----------|----------|
| Every version still in common use | SUM, SUMIFS, IF, IFERROR, INDEX, MATCH, VLOOKUP, EOMONTH |
| Excel 2019 or later | IFS, SWITCH, TEXTJOIN, CONCAT, MAXIFS, MINIFS |
| Excel 2021 or later, and Microsoft 365 | XLOOKUP, FILTER, SORT, UNIQUE, SEQUENCE, LET |
| Excel 2024 and Microsoft 365 | LAMBDA, TEXTSPLIT, TEXTBEFORE, TEXTAFTER, VSTACK, TAKE, CHOOSECOLS |
| Microsoft 365 only | GROUPBY, PIVOTBY, REGEXEXTRACT, TRIMRANGE |

Source: [Microsoft, Excel functions (alphabetical)](https://support.microsoft.com/en-us/excel/excel-functions-alphabetical). To find functions the other version lacks before you send a file, use **File → Info → Check for Issues → Check Compatibility**.

---

[🏠 Back to Home](../README.md)
