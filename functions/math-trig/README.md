# Math & Trigonometry Functions

*Educational only, provided "as is." Not professional advice. See the [full disclaimer](../../README.md#important-disclaimer).*

> **80+ functions for mathematical calculations, rounding operations, and trigonometric computations**

## Quick Navigation

| I want to... | Use this function |
|--------------|-------------------|
| Add numbers | [SUM](./SUM.md) |
| Add with conditions | [SUMIF](./SUMIF.md), [SUMIFS](./SUMIFS.md) |
| Find average | [AVERAGE](./AVERAGE.md) |
| Count numbers | [COUNT](./COUNT.md) |
| Round a number | [ROUND](./ROUND.md), [ROUNDUP](../../01-Functions/Math-Trigonometry/README.md#roundup), [ROUNDDOWN](../../01-Functions/Math-Trigonometry/README.md#rounddown) |
| Multiply and sum arrays | [SUMPRODUCT](./SUMPRODUCT.md) |
| Generate random numbers | [RAND](../../01-Functions/Math-Trigonometry/README.md#rand--randbetween), [RANDBETWEEN](../../01-Functions/Math-Trigonometry/README.md#rand--randbetween) |

---

## All Math & Trig Functions

### Basic Aggregation
| Function | Description | Example |
|----------|-------------|---------|
| [SUM](./SUM.md) | Adds all numbers | `=SUM(A1:A10)` → total |
| [SUMIF](./SUMIF.md) | Sum with one condition | `=SUMIF(A:A,"North",B:B)` |
| [SUMIFS](./SUMIFS.md) | Sum with multiple conditions | `=SUMIFS(C:C,A:A,"North",B:B,">100")` |
| [SUMPRODUCT](./SUMPRODUCT.md) | Multiply arrays and sum | `=SUMPRODUCT(A1:A5,B1:B5)` |
| [AVERAGE](./AVERAGE.md) | Arithmetic mean | `=AVERAGE(A1:A10)` |
| [PRODUCT](../../01-Functions/Math-Trigonometry/README.md#product) | Multiply all numbers | `=PRODUCT(A1:A5)` |
| [SUBTOTAL](../../01-Functions/Math-Trigonometry/README.md#subtotal) | Aggregate that skips filtered-out rows | `=SUBTOTAL(9,A1:A10)` |
| [AGGREGATE](../../01-Functions/Math-Trigonometry/README.md#aggregate) | Flexible aggregation | `=AGGREGATE(9,6,A1:A10)` |

### Counting
| Function | Description | Example |
|----------|-------------|---------|
| [COUNT](./COUNT.md) | Count numeric cells | `=COUNT(A1:A100)` |
| [COUNTA](../../01-Functions/Statistical/README.md#count-counta-countblank) | Count non-empty cells | `=COUNTA(A1:A100)` |
| [COUNTBLANK](../../01-Functions/Statistical/README.md#count-counta-countblank) | Count empty cells | `=COUNTBLANK(A1:A100)` |
| [COUNTIF](../../01-Functions/Math-Trigonometry/README.md#countif) | Count with condition | `=COUNTIF(A:A,">100")` |
| [COUNTIFS](../../01-Functions/Math-Trigonometry/README.md#countifs) | Count with multiple conditions | `=COUNTIFS(A:A,">100",B:B,"<200")` |

### Rounding Functions
| Function | Description | Example |
|----------|-------------|---------|
| [ROUND](./ROUND.md) | Round to digits | `=ROUND(3.567,2)` → 3.57 |
| [ROUNDUP](../../01-Functions/Math-Trigonometry/README.md#roundup) | Always round up | `=ROUNDUP(3.21,1)` → 3.3 |
| [ROUNDDOWN](../../01-Functions/Math-Trigonometry/README.md#rounddown) | Always round down | `=ROUNDDOWN(3.89,1)` → 3.8 |
| [MROUND](../../01-Functions/Math-Trigonometry/README.md#mround) | Round to multiple | `=MROUND(17,5)` → 15 |
| [CEILING](../../01-Functions/Math-Trigonometry/README.md#ceiling) | Round up to multiple | `=CEILING(4.2,1)` → 5 |
| CEILING.MATH | Ceiling with options | `=CEILING.MATH(-4.2,1)` → -4 |
| [FLOOR](../../01-Functions/Math-Trigonometry/README.md#floor) | Round down to multiple | `=FLOOR(4.8,1)` → 4 |
| FLOOR.MATH | Floor with options | `=FLOOR.MATH(-4.8,1)` → -5 |
| [INT](../../01-Functions/Math-Trigonometry/README.md#int) | Round to integer (down) | `=INT(4.9)` → 4 |
| [TRUNC](../../01-Functions/Math-Trigonometry/README.md#trunc) | Truncate to digits | `=TRUNC(4.9)` → 4 |
| EVEN | Round up to even | `=EVEN(3)` → 4 |
| ODD | Round up to odd | `=ODD(4)` → 5 |

### Basic Math Operations
| Function | Description | Example |
|----------|-------------|---------|
| [ABS](../../01-Functions/Math-Trigonometry/README.md#abs) | Absolute value | `=ABS(-5)` → 5 |
| [SIGN](../../01-Functions/Math-Trigonometry/README.md#sign) | Sign of number | `=SIGN(-10)` → -1 |
| [MOD](../../01-Functions/Math-Trigonometry/README.md#mod) | Remainder after division | `=MOD(10,3)` → 1 |
| [QUOTIENT](../../01-Functions/Math-Trigonometry/README.md#quotient) | Integer part of division | `=QUOTIENT(10,3)` → 3 |
| [POWER](../../01-Functions/Math-Trigonometry/README.md#power) | Number raised to power | `=POWER(2,3)` → 8 |
| [SQRT](../../01-Functions/Math-Trigonometry/README.md#sqrt) | Square root | `=SQRT(16)` → 4 |
| SQRTPI | Square root of π×n | `=SQRTPI(2)` |

### Exponential & Logarithmic
| Function | Description | Example |
|----------|-------------|---------|
| [EXP](../../01-Functions/Math-Trigonometry/README.md#exp) | e raised to power | `=EXP(1)` → 2.718... |
| [LN](../../01-Functions/Math-Trigonometry/README.md#ln--log) | Natural logarithm | `=LN(2.718)` → about 1 |
| [LOG](../../01-Functions/Math-Trigonometry/README.md#ln--log) | Logarithm (any base) | `=LOG(100,10)` → 2 |
| LOG10 | Base-10 logarithm | `=LOG10(100)` → 2 |

### Random Numbers
| Function | Description | Example |
|----------|-------------|---------|
| [RAND](../../01-Functions/Math-Trigonometry/README.md#rand--randbetween) | Random decimal 0-1 | `=RAND()` → 0.xxx |
| [RANDBETWEEN](../../01-Functions/Math-Trigonometry/README.md#rand--randbetween) | Random integer in range | `=RANDBETWEEN(1,100)` |
| [RANDARRAY](../../01-Functions/Lookup-Reference/README.md#randarray) | Array of random numbers | `=RANDARRAY(5,5,1,100,TRUE)` |

### Trigonometric Functions
| Function | Description | Example |
|----------|-------------|---------|
| [PI](../../01-Functions/Math-Trigonometry/README.md#pi) | Value of π | `=PI()` → 3.14159... |
| [SIN](../../01-Functions/Math-Trigonometry/README.md#sin-cos-tan) | Sine (radians) | `=SIN(PI()/2)` → 1 |
| [COS](../../01-Functions/Math-Trigonometry/README.md#sin-cos-tan) | Cosine (radians) | `=COS(0)` → 1 |
| [TAN](../../01-Functions/Math-Trigonometry/README.md#sin-cos-tan) | Tangent (radians) | `=TAN(PI()/4)` → 1 |
| [ASIN](../../01-Functions/Math-Trigonometry/README.md#asin-acos-atan) | Arcsine (returns radians) | `=ASIN(0.5)` |
| [ACOS](../../01-Functions/Math-Trigonometry/README.md#asin-acos-atan) | Arccosine | `=ACOS(0.5)` |
| [ATAN](../../01-Functions/Math-Trigonometry/README.md#asin-acos-atan) | Arctangent | `=ATAN(1)` |
| [ATAN2](../../01-Functions/Math-Trigonometry/README.md#atan2) | Arctangent from x,y | `=ATAN2(1,1)` |
| [RADIANS](../../01-Functions/Math-Trigonometry/README.md#radians--degrees) | Convert degrees to radians | `=RADIANS(180)` → π |
| [DEGREES](../../01-Functions/Math-Trigonometry/README.md#radians--degrees) | Convert radians to degrees | `=DEGREES(PI())` → 180 |

### Matrix Functions
| Function | Description | Example |
|----------|-------------|---------|
| [MMULT](../../01-Functions/Math-Trigonometry/README.md#mmult) | Matrix multiplication | `=MMULT(A1:B2,D1:E2)` |
| [MDETERM](../../01-Functions/Math-Trigonometry/README.md#mdeterm) | Matrix determinant | `=MDETERM(A1:C3)` |
| [MINVERSE](../../01-Functions/Math-Trigonometry/README.md#minverse) | Matrix inverse | `=MINVERSE(A1:C3)` |

### Combinatorics
| Function | Description | Example |
|----------|-------------|---------|
| [FACT](../../01-Functions/Math-Trigonometry/README.md#fact--factdouble) | Factorial | `=FACT(5)` → 120 |
| [FACTDOUBLE](../../01-Functions/Math-Trigonometry/README.md#fact--factdouble) | Double factorial | `=FACTDOUBLE(6)` → 48 |
| [COMBIN](../../01-Functions/Math-Trigonometry/README.md#combin--combina) | Combinations | `=COMBIN(10,3)` → 120 |
| [COMBINA](../../01-Functions/Math-Trigonometry/README.md#combin--combina) | Combinations with repetition | `=COMBINA(5,3)` → 35 |
| PERMUT | Permutations | `=PERMUT(10,3)` → 720 |
| [GCD](../../01-Functions/Math-Trigonometry/README.md#gcd--lcm) | Greatest common divisor | `=GCD(24,36)` → 12 |
| [LCM](../../01-Functions/Math-Trigonometry/README.md#gcd--lcm) | Least common multiple | `=LCM(4,6)` → 12 |

### Advanced Math
| Function | Description | Example |
|----------|-------------|---------|
| SERIESSUM | Sum of power series | Complex scientific |
| [MULTINOMIAL](../../01-Functions/Math-Trigonometry/README.md#multinomial) | Multinomial coefficient | `=MULTINOMIAL(2,3,4)` |
| SUMSQ | Sum of squares | `=SUMSQ(1,2,3)` → 14 |
| [SUMX2MY2](../../01-Functions/Math-Trigonometry/README.md#sumx2my2-sumx2py2-sumxmy2) | Sum of x²-y² | Statistical use |
| [SUMX2PY2](../../01-Functions/Math-Trigonometry/README.md#sumx2my2-sumx2py2-sumxmy2) | Sum of x²+y² | Statistical use |
| [SUMXMY2](../../01-Functions/Math-Trigonometry/README.md#sumx2my2-sumx2py2-sumxmy2) | Sum of (x-y)² | Statistical use |

---

## Common Formulas

### Running Total
```excel
=SUM($A$2:A2)
```
Copy down - creates cumulative sum.

### Weighted Average
```excel
=SUMPRODUCT(Scores, Weights)/SUM(Weights)
```

### Percentage of Total
```excel
=A2/SUM($A$2:$A$10)
```

### Count Unique Values
```excel
=SUMPRODUCT((A2:A100<>"")/COUNTIF(A2:A100,A2:A100&""))
```
Ignores blank cells. The shorter `1/COUNTIF(...)` form returns #DIV/0! if the range has a blank.

### Check If Even or Odd
```excel
=IF(MOD(A1,2)=0, "Even", "Odd")
```

### Round to Nearest 5
```excel
=MROUND(A1, 5)
```
Both arguments must have the same sign, or MROUND returns #NUM!.

### Calculate Tax
```excel
=SUM(Subtotals) * TaxRate
```

---

## Tips & Best Practices

1. **Use SUM over + operator** for ranges: `=SUM(A1:A100)` is cleaner and faster than `=A1+A2+...+A100`

2. **SUMIFS > SUMPRODUCT** for simple conditions (better performance)

3. **AGGREGATE** ignores errors and hidden rows - `=AGGREGATE(9,6,range)` sums and ignores errors; option 7 ignores errors and hidden rows

4. **Avoid volatile functions** in large workbooks: RAND, RANDBETWEEN, and NOW recalculate constantly

5. **Name your ranges** for clearer formulas: `=SUM(MonthlySales)` beats `=SUM(B2:B13)`

---

[🏠 Back to Home](../../README.md) | [📖 All Functions A-Z](../../13-Quick-Reference/Functions-A-Z.md)
