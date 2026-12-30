# Error Handling Solutions

*Educational only, provided "as is." Not professional advice. See the [full disclaimer](../../README.md#important-disclaimer).*

> **Catch, prevent, and gracefully handle errors in your Excel formulas**

> **Copying formulas:** Text after `//` or `→`, and labels in front of the `=`, are notes. Copy only from the `=` to the end of the formula. "2021+ / 365" means Excel 2021, 2024, and Microsoft 365.

## Quick Solutions

| Error | Meaning | Solution |
|-------|---------|----------|
| #N/A | Value not found | [IFNA](#handle-na-errors) or [IFERROR](#handle-any-error) |
| #DIV/0! | Division by zero | [Check before dividing](#prevent-division-by-zero) |
| #VALUE! | Wrong argument type | [Validate data types](#handle-value-errors) |
| #REF! | Invalid reference | [Fix cell references](#prevent-ref-errors) |
| #NAME? | Unknown function/name | [Check spelling](#fix-name-errors) |
| #NUM! | Invalid number | [Validate numeric inputs](#handle-num-errors) |
| Any error | Catch all | [IFERROR](#handle-any-error) |

---

## Handle #N/A Errors

### The Challenge
VLOOKUP, XLOOKUP, and MATCH return #N/A when they can't find the value.

### Quick Answer
```excel
=IFNA(formula, value_if_na)           // Catches only #N/A
=IFERROR(formula, value_if_error)     // Catches all errors
```

### Full Example

**Problem Formula:**
```excel
=VLOOKUP("Unknown", A2:B10, 2, FALSE)
```
**Result:** `#N/A`

**Solution 1 - IFNA:**
```excel
=IFNA(VLOOKUP("Unknown", A2:B10, 2, FALSE), "Not found")
```
**Result:** `Not found`

**Solution 2 - XLOOKUP (has built-in handling):**
```excel
=XLOOKUP("Unknown", A2:A10, B2:B10, "Not found")
```

### When to Use IFNA vs IFERROR

| Use IFNA when... | Use IFERROR when... |
|------------------|---------------------|
| Only catching lookup failures | Catching any calculation error |
| Want other errors visible | Want to hide all errors |
| You need to trust the total | The cell is for display and any failure means the same thing |

---

## Prevent Division by Zero

### The Challenge
Dividing by zero or an empty cell causes #DIV/0! error.

### Quick Answer
```excel
=IF(B2=0, "N/A", A2/B2)               // Say the ratio cannot be calculated
=IF(B2=0, "", A2/B2)                  // Return blank if divisor is 0
=IF(B2=0, 0, A2/B2)                   // Return 0 (only if 0 is a true answer)
=IFERROR(A2/B2, 0)                    // Catches every error, not just division by zero
```
A 0 looks like a real result and pulls down averages. Text such as "N/A" is skipped by `SUM` and `AVERAGE` but gives `#VALUE!` in `+` or `*` formulas.

### Full Example

**Data:**
| A | B |
|---|---|
| Revenue | Units |
| 1000 | 50 |
| 500 | 0 |
| 750 | 25 |

**Problem Formula:** `=A2/B2`

**Row 2 Result:** `20`
**Row 3 Result:** `#DIV/0!` ← Problem!

**Solution Formula:** `=IF(B2=0, "N/A", A2/B2)`

**Row 3 Result:** `N/A`

### Best Practice
```excel
=IF(B2=0, "No units sold", ROUND(A2/B2, 2))
```
- Checks for zero first
- Provides meaningful message
- Rounds the result. `ROUND` changes the stored value, so round only at the final step

---

## Handle Any Error

### The Challenge
You want to catch ANY error and replace it with something useful.

### Quick Answer
```excel
=IFERROR(formula, value_if_error)
```

### Full Example

**Complex formula that might fail:**
```excel
=INDEX(Data, MATCH(A2, IDs, 0), MATCH(B2, Headers, 0))
```

**Error-proof version:**
```excel
=IFERROR(INDEX(Data, MATCH(A2, IDs, 0), MATCH(B2, Headers, 0)), "Check inputs")
```

### Error Types Caught by IFERROR

| Error | Typical Cause |
|-------|---------------|
| #DIV/0! | Division by zero |
| #N/A | Lookup not found |
| #VALUE! | Wrong data type |
| #REF! | Invalid reference |
| #NAME? | Unknown function name |
| #NUM! | Invalid number |
| #NULL! | Incorrect range |
| #SPILL!, #CALC! | Blocked spill area, or empty array (2021+ / 365) |

### Warning
IFERROR hides ALL errors - this can mask real problems. A total built on `IFERROR(..., 0)` can be wrong with nothing on screen to show it. Use sparingly, and count what you hid:
```excel
=SUMPRODUCT(--ISERROR(A2:A100))       // Number of error cells in the source range
```

---

## Handle #VALUE! Errors

### The Challenge
#VALUE! occurs when a formula expects a number but gets text (or vice versa).

### Quick Answer
```excel
=IFERROR(A2*B2, "Invalid data")
=IF(ISNUMBER(A2), A2*B2, "Not a number")
```

### Common Causes

| Cause | Example | Fix |
|-------|---------|-----|
| Text in calculation | `="abc"*10` | Correct the source. (Text that looks like a number, `="5"*10`, does calculate and gives 50) |
| Text that is not a date | `=DATEVALUE("date")+1` | Check date format |
| Space in "empty" cell | `=A1*2` (A1 has space) | Delete the space, or use `=N(A1)*2` to treat text as 0 |

### Validate Before Calculating
```excel
=IF(AND(ISNUMBER(A2), ISNUMBER(B2)), A2*B2, "Invalid input")
```

---

## Prevent #REF! Errors

### The Challenge
#REF! occurs when a formula references a cell that was deleted.

### Prevention Tips

1. **Use Tables:** Table references adjust when you delete rows. Deleting a column that a formula uses still gives #REF!
2. **Use Named Ranges:** Easier to find and repair in Name Manager. Deleting every cell in the range still breaks the name
3. **Use INDIRECT carefully:** Can cause #REF! if the text reference is invalid

### Quick Fix
1. Press Ctrl+Z right away. Undo is the only easy way to get the reference back
2. If it is too late, find every broken formula: Ctrl+F, search for `#REF!`, Look in: Formulas
3. Rebuild each reference from a prior version of the file

Do not wrap the formula in `IFERROR`. The reference is gone for good, and hiding the error only hides the missing number.

---

## Fix #NAME? Errors

### The Challenge
#NAME? means Excel doesn't recognize something in your formula.

### Common Causes & Fixes

| Cause | Example | Fix |
|-------|---------|-----|
| Misspelled function | `=VLOKUP(...)` | `=VLOOKUP(...)` |
| Missing quotes | `=VLOOKUP(North,...)` | `=VLOOKUP("North",...)` |
| Undefined name | `=SUM(SalesData)` | Define the named range |
| Function not in your version | `=XLOOKUP(...)` in Excel 2019 | Use INDEX/MATCH, or upgrade |

### Text Must Be in Quotes
```excel
Wrong:  =IF(A1=Yes, "OK", "No")
Right:  =IF(A1="Yes", "OK", "No")
```

---

## Handle #NUM! Errors

### The Challenge
#NUM! occurs when a calculation produces an invalid numeric result.

### Common Causes

| Cause | Example | Fix |
|-------|---------|-----|
| Negative square root | `=SQRT(-4)` | Check input is zero or positive |
| IRR can't converge | `=IRR(bad_data)` | Check cash flows |
| Number too large | `=FACT(200)` | Reduce input |

### Example - Safe Square Root
```excel
=IF(A2>=0, SQRT(A2), "Cannot compute")
```

---

## Create Error-Proof Formulas

### The Complete Error-Handling Pattern

**Basic Pattern:**
```excel
=IFERROR(formula, fallback_value)
```

**With Specific Message:**
```excel
=IFNA(VLOOKUP(A2, Table, 2, FALSE), "ID not found in database")
```

**With Alternative Calculation:**
```excel
=IFERROR(A2/B2, "Estimate: "&TEXT(A2/AVERAGE(B:B), "0.00"))
```
Label any substitute value. An unlabeled estimate looks the same as a calculated result.

**Nested Error Handling:**
```excel
=IFNA(VLOOKUP(A2, Table1, 2, FALSE),
      IFNA(VLOOKUP(A2, Table2, 2, FALSE), "Not in either table"))
```

### Validate Inputs First (Better Practice)
```excel
=IF(ISBLANK(A2), "Enter ID",
    IF(ISNUMBER(A2), VLOOKUP(A2, Data, 2, FALSE), "ID must be a number"))
```

---

## Error Checking Functions

### Test for Specific Errors
```excel
=ISERROR(A2)      // TRUE if any error
=ISNA(A2)         // TRUE if #N/A
=ISERR(A2)        // TRUE if error but NOT #N/A
=ISNUMBER(A2)     // TRUE if number (not error, not text)
=ISTEXT(A2)       // TRUE if text
=ISBLANK(A2)      // TRUE if empty
```

### Identify Error Type
```excel
=ERROR.TYPE(A2)
```
Returns: 1=#NULL!, 2=#DIV/0!, 3=#VALUE!, 4=#REF!, 5=#NAME?, 6=#NUM!, 7=#N/A

### Create Custom Error Messages
```excel
=IF(ISERROR(A2/B2),
    SWITCH(ERROR.TYPE(A2/B2),
           2, "Division by zero",
           3, "Invalid value",
           7, "Data not found",
           "Unknown error"),
    A2/B2)
```
`SWITCH` needs Excel 2019 or later.

---

## Best Practices

1. **Don't over-use IFERROR** - It can hide real problems
2. **Use IFNA for lookups** - More specific than IFERROR
3. **Validate inputs first** - Better than catching errors after
4. **Test without error handling** - Debug formulas before wrapping
5. **Provide meaningful messages** - "Error" is less helpful than "Product ID not found"

---

## Related Solutions

- [Lookups](../lookups/README.md) - Lookup formulas that often need error handling
- [Conditional Calculations](../conditional-calculations/README.md) - Using IF to prevent errors
- [Troubleshooting](../../troubleshooting/README.md) - Debug formula problems

---

[🏠 Back to Home](../../README.md) | [🎯 All Solutions](../README.md)
