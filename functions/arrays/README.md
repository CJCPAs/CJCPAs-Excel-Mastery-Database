# Dynamic Array Functions (Excel 2021+, 2024+ and 365)

*Educational only, provided "as is." Not professional advice. See the [full disclaimer](../../README.md#important-disclaimer).*

> **Filter, sort, and transform data with spilling arrays**

## Function Quick Reference

**Version check:** rows from FILTER to XMATCH need Excel 2021 or later (or Microsoft 365). Rows from CHOOSECOLS to TEXTSPLIT need Excel 2024 or later (or 365). They are not in Excel 2021. GROUPBY, PIVOTBY and TRIMRANGE are Microsoft 365 only. Source: [Excel functions by category](https://support.microsoft.com/en-us/excel/excel-functions-by-category).

| Function | Purpose | Example |
|----------|---------|---------|
| **FILTER** | Filter rows | `=FILTER(A:D, B:B="North")` |
| **SORT** | Sort data | `=SORT(A1:C10, 2, -1)` |
| **SORTBY** | Sort by other column | `=SORTBY(A:B, C:C, -1)` |
| **UNIQUE** | Unique values | `=UNIQUE(A2:A100)` |
| **SEQUENCE** | Number series | `=SEQUENCE(10,1,1,1)` |
| **RANDARRAY** | Random array | `=RANDARRAY(5,3,1,100,TRUE)` |
| **XLOOKUP** | Modern lookup | `=XLOOKUP(val,lookup,return)` |
| **XMATCH** | Modern match | `=XMATCH(val,array)` |
| **CHOOSECOLS** | Select columns | `=CHOOSECOLS(A:D,1,3)` |
| **CHOOSEROWS** | Select rows | `=CHOOSEROWS(A1:D10,1,5)` |
| **TAKE** | First/last N | `=TAKE(array,5)` |
| **DROP** | Remove first/last N | `=DROP(array,2)` |
| **EXPAND** | Expand array | `=EXPAND(A1:B2,5,5)` |
| **VSTACK** | Stack vertically | `=VSTACK(A1:A5,B1:B3)` |
| **HSTACK** | Stack horizontally | `=HSTACK(A1:A5,B1:B5)` |
| **WRAPCOLS** | Wrap to columns | `=WRAPCOLS(A1:A12,4)` |
| **WRAPROWS** | Wrap to rows | `=WRAPROWS(A1:L1,4)` |
| **TOCOL** | Convert to column | `=TOCOL(A1:D3)` |
| **TOROW** | Convert to row | `=TOROW(A1:A10)` |
| **TEXTSPLIT** | Split text | `=TEXTSPLIT(A1,",")` |

## Common Patterns

### Top 5 by Value (Excel 2024+ / 365)
```excel
=TAKE(SORT(A1:C100, 3, -1), 5)
```

### Unique Sorted List
```excel
=SORT(UNIQUE(A2:A100))
```

### Filter Multiple Criteria
```excel
=FILTER(Data, (Region="North")*(Sales>1000))
```

### Generate Date Series
```excel
=SEQUENCE(30,1,TODAY(),1)
```
Format the result cells as dates; the formula returns date serial numbers.

---

[📚 Full Advanced Solutions](../../solutions/advanced/) | [🏠 Back to Home](../../README.md)
