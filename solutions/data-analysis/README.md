# Data Analysis Solutions

*Educational only, provided "as is." Not professional advice. See the [full disclaimer](../../README.md#important-disclaimer).*

> **Statistical analysis, trends, distributions, and insights**

> **Copying formulas:** Text after `//` or `→`, and labels in front of the `=`, are notes. Copy only from the `=` to the end of the formula. "2021+ / 365" means Excel 2021, 2024, and Microsoft 365.

## Quick Solutions

| I want to... | Solution |
|--------------|----------|
| Find average/median | [Central Tendency](#central-tendency) |
| Measure spread/variance | [Dispersion](#dispersion-measures) |
| Find percentiles/quartiles | [Percentiles](#percentiles-and-quartiles) |
| Rank data | [Ranking](#ranking-data) |
| Find outliers | [Outlier Detection](#outlier-detection) |
| Analyze frequency | [Frequency Distribution](#frequency-distribution) |
| Calculate correlation | [Correlation](#correlation-analysis) |
| Trend analysis | [Trend Lines](#trend-analysis) |
| Compare groups | [Group Comparisons](#group-comparisons) |
| Forecast future values | [Forecasting](#forecasting) |

---

## Central Tendency

### Mean (Average)
```excel
=AVERAGE(A1:A100)              → Arithmetic mean
=AVERAGEIF(A:A, ">0", B:B)     → Average with criteria
=AVERAGEIFS(C:C, A:A, "North", B:B, ">100")  → Multiple criteria
```

### Median (Middle Value)
```excel
=MEDIAN(A1:A100)               → Middle value (50th percentile)
```

### Mode (Most Frequent)
```excel
=MODE.SNGL(A1:A100)            → Single most common value
=MODE.MULT(A1:A100)            → All modes (array; before Excel 2021, select several cells and press Ctrl+Shift+Enter)
```

### Trimmed Mean (Exclude Extremes)
```excel
=TRIMMEAN(A1:A100, 0.1)        → Exclude top/bottom 5% each
```

### Weighted Average
```excel
=SUMPRODUCT(Values, Weights) / SUM(Weights)
=SUMPRODUCT(A1:A10, B1:B10) / SUM(B1:B10)
```

### When to Use Each

| Measure | Best For |
|---------|----------|
| Mean | Symmetric data, no outliers |
| Median | Skewed data, with outliers |
| Mode | Categorical data |
| Trimmed Mean | Data with extreme values |

---

## Dispersion Measures

### Standard Deviation
```excel
=STDEV.S(A1:A100)              → Sample standard deviation
=STDEV.P(A1:A100)              → Population standard deviation
```

### Variance
```excel
=VAR.S(A1:A100)                → Sample variance
=VAR.P(A1:A100)                → Population variance
```

### Range
```excel
=MAX(A1:A100) - MIN(A1:A100)
```

### Interquartile Range (IQR)
```excel
=QUARTILE.INC(A1:A100, 3) - QUARTILE.INC(A1:A100, 1)
```

### Coefficient of Variation
```excel
=STDEV.S(A1:A100) / AVERAGE(A1:A100)
```
(Relative variability - useful for comparing datasets)

### Mean Absolute Deviation
```excel
=AVEDEV(A1:A100)
```
(Works in every version. The longhand form `=AVERAGE(ABS(A1:A100-AVERAGE(A1:A100)))` needs Ctrl+Shift+Enter in Excel 2019 and earlier.)

---

## Percentiles and Quartiles

### Specific Percentile
```excel
=PERCENTILE.INC(A1:A100, 0.9)     → 90th percentile
=PERCENTILE.INC(A1:A100, 0.25)    → 25th percentile (Q1)
=PERCENTILE.INC(A1:A100, 0.5)     → 50th percentile (Median)
=PERCENTILE.INC(A1:A100, 0.75)    → 75th percentile (Q3)
```

### Quartiles
```excel
=QUARTILE.INC(A1:A100, 0)    → Minimum
=QUARTILE.INC(A1:A100, 1)    → Q1 (25th percentile)
=QUARTILE.INC(A1:A100, 2)    → Q2 (Median)
=QUARTILE.INC(A1:A100, 3)    → Q3 (75th percentile)
=QUARTILE.INC(A1:A100, 4)    → Maximum
```

### Five-Number Summary
| Statistic | Formula |
|-----------|---------|
| Min | `=MIN(A:A)` |
| Q1 | `=QUARTILE.INC(A:A, 1)` |
| Median | `=MEDIAN(A:A)` |
| Q3 | `=QUARTILE.INC(A:A, 3)` |
| Max | `=MAX(A:A)` |

### Percentile Rank
What percentile is a specific value?
```excel
=PERCENTRANK.INC(A1:A100, value)
=PERCENTRANK.INC(A1:A100, 75)     → 0.65 means 65th percentile
```

---

## Ranking Data

### Simple Rank
```excel
=RANK.EQ(A1, $A$1:$A$100, 0)      → Descending (largest = 1)
=RANK.EQ(A1, $A$1:$A$100, 1)      → Ascending (smallest = 1)
```

### Average Rank for Ties
```excel
=RANK.AVG(A1, $A$1:$A$100, 0)     → Ties get average rank
```

### Top N Values
```excel
=LARGE(A1:A100, 1)               → Largest value
=LARGE(A1:A100, 5)               → 5th largest
=SMALL(A1:A100, 1)               → Smallest value
=SMALL(A1:A100, 5)               → 5th smallest
```

### Dynamic Top 5 List
```excel
=SORT(A2:B100, 2, -1)            → Sort by column 2, descending (Excel 2021+ / 365)
=TAKE(SORT(A2:B100, 2, -1), 5)   → Top 5 rows (Excel 2024+ / 365)
```

### Rank with Criteria
Rank within groups:
```excel
=SUMPRODUCT(($B$2:$B$100=B2)*($C$2:$C$100>C2))+1
```
(Counts how many in same group have higher value, +1)

---

## Outlier Detection

A flagged value is a question to follow up, not proof of an error. Do not delete it because a formula flagged it.

### IQR Method (Most Common)
```excel
Q1:          =QUARTILE.INC(A:A, 1)
Q3:          =QUARTILE.INC(A:A, 3)
IQR:         =Q3 - Q1
Lower Bound: =Q1 - 1.5 * IQR
Upper Bound: =Q3 + 1.5 * IQR
Is Outlier:  =OR(A1 < LowerBound, A1 > UpperBound)
```

### Z-Score Method
```excel
Z-Score:     =(A1 - AVERAGE($A:$A)) / STDEV.S($A:$A)
Is Outlier:  =ABS(Z-Score) > 3    → TRUE if outlier
```

### Flag Outliers
```excel
=IF(OR(A1 < $B$1, A1 > $B$2), "Outlier", "Normal")
```
Where B1 = lower bound, B2 = upper bound

### Count Outliers
```excel
=COUNTIF(A:A, "<" & LowerBound) + COUNTIF(A:A, ">" & UpperBound)
```

---

## Frequency Distribution

### FREQUENCY Function
```excel
=FREQUENCY(data_array, bins_array)
```

### Full Example

**Data in A1:A100, Bins in C1:C5:**
| Bin | Meaning |
|-----|---------|
| 20 | ≤20 |
| 40 | 21-40 |
| 60 | 41-60 |
| 80 | 61-80 |
| 100 | 81-100 |

**Formula:** `=FREQUENCY(A1:A100, C1:C5)`

Enter it in D1. In Excel 2019 and earlier, first select D1:D6, then press Ctrl+Shift+Enter.

**Result (in D1:D6):**
| Count | Range |
|-------|-------|
| 12 | ≤20 |
| 25 | 21-40 |
| 35 | 41-60 |
| 20 | 61-80 |
| 8 | 81-100 |
| 0 | >100 |

### Using COUNTIFS for Bins
```excel
=COUNTIFS(A:A, ">"&C1, A:A, "<="&C2)
```
This counts values above C1 up to and including C2, the same way `FREQUENCY` treats bins.

### Histogram
1. Select the **raw data** (A1:A100), not the frequency counts
2. Insert → Charts → Histogram. Excel sets the bins, which you can change under Format Axis
3. To chart counts you already have, use a Column chart with the bins as labels

---

## Correlation Analysis

### Correlation Coefficient
```excel
=CORREL(A1:A100, B1:B100)
```

**Interpretation:**
| Value | Meaning |
|-------|---------|
| +1 | Perfect positive |
| +0.7 to +1 | Strong positive |
| +0.3 to +0.7 | Moderate positive |
| -0.3 to +0.3 | Weak/None |
| -0.7 to -0.3 | Moderate negative |
| -1 to -0.7 | Strong negative |
| -1 | Perfect negative |

### Covariance
```excel
=COVARIANCE.S(A1:A100, B1:B100)    → Sample
=COVARIANCE.P(A1:A100, B1:B100)    → Population
```

### R-Squared (Coefficient of Determination)
```excel
=RSQ(known_ys, known_xs)
=CORREL(A:A, B:B)^2                → Square of correlation
```

---

## Trend Analysis

### Linear Trend Line Values
```excel
=TREND(known_ys, known_xs, new_xs)
```

### Slope of Trend
```excel
=SLOPE(known_ys, known_xs)
```
(Rate of change per unit X)

### Y-Intercept
```excel
=INTERCEPT(known_ys, known_xs)
```

### Full Trend Equation
```
Y = SLOPE * X + INTERCEPT
```

### Example - Sales Trend

| Month | Sales |
|-------|-------|
| 1 | 100 |
| 2 | 115 |
| 3 | 125 |
| 4 | 140 |

```excel
Slope:      =SLOPE(B1:B4, A1:A4)     → 13
Intercept:  =INTERCEPT(B1:B4, A1:A4) → 87.5
Month 5:    =TREND(B1:B4, A1:A4, 5)  → 152.5
```

### Growth Rate
```excel
=GROWTH(known_ys, known_xs, new_xs)   → Exponential trend
=INDEX(LOGEST(known_ys, known_xs), 1) - 1   → Growth rate per period
```

---

## Group Comparisons

### Compare Averages
```excel
Group A Average:  =AVERAGEIF(Category, "A", Values)
Group B Average:  =AVERAGEIF(Category, "B", Values)
Difference:       =GroupA - GroupB
% Difference:     =(GroupA - GroupB) / GroupB
```

### Summary by Group

| Group | Count | Sum | Average | Min | Max |
|-------|-------|-----|---------|-----|-----|
| A | =COUNTIF | =SUMIF | =AVERAGEIF | - | - |
| B | =COUNTIF | =SUMIF | =AVERAGEIF | - | - |

### Min/Max by Group
```excel
=MINIFS(Values, Category, "A")
=MAXIFS(Values, Category, "A")
```
Needs Excel 2019 or later. Both return 0, not an error, when nothing matches.

### Full Comparison Table
```excel
Count:   =COUNTIF(Cat, A1)
Sum:     =SUMIF(Cat, A1, Values)
Average: =AVERAGEIF(Cat, A1, Values)
StdDev:  =STDEV.S(IF(Cat=A1, Values))
```
In Excel 2019 and earlier, confirm the StdDev formula with Ctrl+Shift+Enter.

---

## Forecasting

These functions extend past patterns. They know nothing about new contracts, price changes, or one-time events, so state your assumptions next to any forecast you share.

### Simple Linear Forecast
```excel
=FORECAST.LINEAR(new_x, known_ys, known_xs)
```
Needs Excel 2016 or later. Earlier versions use `FORECAST` with the same arguments.

### FORECAST.ETS (Seasonal/Time Series)
```excel
=FORECAST.ETS(target_date, values, dates)
```

**Options:**
```excel
=FORECAST.ETS(target, values, dates, seasonality, data_completion, aggregation)
```

### Moving Average
```excel
3-Period: =AVERAGE(A1:A3)      → Copy down
5-Period: =AVERAGE(A1:A5)
```

### Exponential Smoothing
```excel
=Previous_Smooth + Alpha * (Actual - Previous_Smooth)
```
Where Alpha = smoothing factor (0.1 to 0.3 typical)

### Forecast Sheet (Quick Method)
1. Select date + value columns
2. Data → Forecast Sheet
3. Configure options
4. Create

---

## Statistical Tests Quick Reference

### T-Test (Compare Two Means)
```excel
=T.TEST(array1, array2, tails, type)
```
Returns the p-value (a probability), not the t-statistic.
- tails: 1 or 2
- type: 1=paired, 2=equal variance, 3=unequal variance

### Chi-Square Test
```excel
=CHISQ.TEST(actual_range, expected_range)
```

### F-Test (Compare Variances)
```excel
=F.TEST(array1, array2)
```

---

## Data Analysis Toolpak

Enable: File → Options → Add-ins → Manage: Excel Add-ins → Go → check **Analysis ToolPak** → OK

Its results are fixed values. They do not update when the data changes, so rerun the tool.

### Available Tools
| Tool | Purpose |
|------|---------|
| Descriptive Statistics | Summary stats |
| Histogram | Frequency distribution |
| Correlation | Correlation matrix |
| Regression | Linear regression |
| t-Test | Compare means |
| ANOVA | Compare multiple groups |
| Moving Average | Smoothed trend |
| Exponential Smoothing | Forecast |

### Using Descriptive Statistics
1. Data → Data Analysis → Descriptive Statistics
2. Select input range
3. Check "Summary statistics"
4. Click OK

**Output includes:** Mean, StdError, Median, Mode, StdDev, Variance, Kurtosis, Skewness, Range, Min, Max, Sum, Count

---

## Common Formulas Summary

| Analysis | Formula |
|----------|---------|
| Average | `=AVERAGE(range)` |
| Median | `=MEDIAN(range)` |
| Std Dev | `=STDEV.S(range)` |
| Variance | `=VAR.S(range)` |
| Min | `=MIN(range)` |
| Max | `=MAX(range)` |
| Range | `=MAX(range)-MIN(range)` |
| Percentile | `=PERCENTILE.INC(range, k)` |
| Rank | `=RANK.EQ(value, range)` |
| Correlation | `=CORREL(range1, range2)` |
| Slope | `=SLOPE(y_range, x_range)` |
| Forecast | `=FORECAST.LINEAR(x, y_range, x_range)` |

---

## Related Solutions

- [Conditional Calculations](../conditional-calculations/README.md) - SUMIFS, COUNTIFS
- [Reporting](../reporting/README.md) - Display analysis results
- [Lookups](../lookups/README.md) - Retrieve related data

---

[🏠 Back to Home](../../README.md) | [🎯 All Solutions](../README.md)
