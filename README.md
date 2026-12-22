# Power BI DAX Bug Patterns & PL-300 Debugging Cheatsheet

A concise, practical reference for the **10 most common Power BI DAX bugs** in production reports, BI technical interviews, and Microsoft **PL-300** exams — with broken code, root-cause Filter Context breakdown, working fixes, and reproducible sample data.

> **Interactive Browser Practice (Mac & Windows, Zero Install):** Every pattern below links to a free, no-signup interactive drill on [DAXLens](https://daxlens.qthink.ai/?utm_source=github&utm_medium=repo&utm_campaign=dax_bug_patterns) where you can click any wrong matrix cell (including the Grand Total) to inspect active filters and surviving fact rows live. *(Independent community study resource, not affiliated with Microsoft.)*

---

## Quick Index

| # | Bug Symptom | Root Cause | Core Fix Pattern | Interactive Drill / Guide |
|---|---|---|---|---|
| 1 | Matrix Grand Total overpays by `$3,700` (`$11,800` vs `$8,100`) | `IF()` evaluated once on unfiltered total row | `SUMX(VALUES(...), IF(...))` | [Try Free Drill #11](https://daxlens.qthink.ai/drill/debug-broken-grand-total-if?utm_source=github&utm_campaign=dax_bug_patterns) · [Guide](https://daxlens.qthink.ai/guides/why-dax-grand-total-is-wrong?utm_source=github&utm_campaign=dax_bug_patterns) |
| 2 | `RANKX()` returns `1` on every single row | Matrix row shrinks table argument to 1 row | `RANKX(ALL(Dim[Col]), [Measure], , DESC, Dense)` | [Try Free Drill #26](https://daxlens.qthink.ai/drill/debug-rankx-returns-all-ones?utm_source=github&utm_campaign=dax_bug_patterns) · [Guide](https://daxlens.qthink.ai/guides/why-dax-rankx-returns-1?utm_source=github&utm_campaign=dax_bug_patterns) |
| 3 | Every category shows `100%` of total | Denominator keeps current row filter | `DIVIDE([Sales], CALCULATE([Sales], ALL(Dim[Category])))` | [Try Free Drill #07](https://daxlens.qthink.ai/drill/percent-of-total-all?utm_source=github&utm_campaign=dax_bug_patterns) · [Guide](https://daxlens.qthink.ai/guides/dax-all-vs-allselected?utm_source=github&utm_campaign=dax_bug_patterns) |
| 4 | Filtered % of total rows don't add up to `100%` | `ALL()` ignores outer page slicers | Replace `ALL()` with `ALLSELECTED()` | [Guide: ALL vs ALLSELECTED](https://daxlens.qthink.ai/guides/dax-all-vs-allselected?utm_source=github&utm_campaign=dax_bug_patterns) |
| 5 | `CALCULATE` makes Japan row show USA revenue | Predicate on same column replaces existing filter | Wrap filter in `KEEPFILTERS(...)` | [Try Free Drill #06](https://daxlens.qthink.ai/drill/calculate-override-usa?utm_source=github&utm_campaign=dax_bug_patterns) · [Guide](https://daxlens.qthink.ai/guides/dax-calculate-vs-keepfilters?utm_source=github&utm_campaign=dax_bug_patterns) |
| 6 | `DISTINCTCOUNT` total (`6`) ≠ sum of rows (`4+4+5=13`) | Cross-category repeat buyers deduplicated at total | Keep plain `DISTINCTCOUNT` (usually right!) | [Try Free Drill #04](https://daxlens.qthink.ai/drill/active-customers-distinctcount?utm_source=github&utm_campaign=dax_bug_patterns) · [Guide](https://daxlens.qthink.ai/guides/dax-distinctcount-grand-total?utm_source=github&utm_campaign=dax_bug_patterns) |
| 7 | `SUM(Qty * Price)` throws syntax error / wrong math | `SUM()` accepts only one column; no Row Context | `SUMX(FactSales, FactSales[Qty] * FactSales[Price])` | [Try Free Drill #01](https://daxlens.qthink.ai/drill/dynamic-revenue-sumx?utm_source=github&utm_campaign=dax_bug_patterns) · [Guide](https://daxlens.qthink.ai/guides/dax-sum-vs-sumx?utm_source=github&utm_campaign=dax_bug_patterns) |
| 8 | `AVERAGE(UnitPrice)` skews category & grand total | Equal weight per invoice line ignores quantity | `DIVIDE([Total Revenue], SUM(FactSales[Quantity]))` | [Try Free Drill #27](https://daxlens.qthink.ai/drill/debug-average-of-averages-paradox?utm_source=github&utm_campaign=dax_bug_patterns) · [Guide](https://daxlens.qthink.ai/guides/dax-average-of-averages-wrong?utm_source=github&utm_campaign=dax_bug_patterns) |
| 9 | Bare `SUM()` inside `SUMX(VALUES(...))` repeats grand total | Missing Context Transition from Row to Filter Context | Call `[Measure]` or wrap in `CALCULATE(SUM(...))` | [Guide: Row vs Filter Context](https://daxlens.qthink.ai/guides/dax-row-context-vs-filter-context?utm_source=github&utm_campaign=dax_bug_patterns) |
| 10 | Division by zero shows `Infinity` or breaks visuals | Raw `/` operator with zero denominator | `DIVIDE(Numerator, Denominator)` | [Try Free Drill #03](https://daxlens.qthink.ai/drill/safe-gross-margin-divide?utm_source=github&utm_campaign=dax_bug_patterns) |

---

## Deep Dive: The Top 5 Bugs That Break Real Power BI Reports

### 1. The Broken `IF()` Grand Total (`$11,800` vs `$8,100`)

**Sample Data:** [`datasets/FactOrders_RegionalBonus.csv`](./datasets/FactOrders_RegionalBonus.csv)

**Business Rule:** Pay a 10% regional bonus only when a region's revenue exceeds `$25,000`.
- North (`$36,000`) → `$3,600`
- South (`$18,000`) → `$0`
- East (`$45,000`) → `$4,500`
- West (`$19,000`) → `$0`
- **Expected Grand Total:** `$8,100`

```dax
-- BROKEN: Every detail row is right, but Grand Total tests $118,000 > $25,000 once and pays $11,800!
Regional Bonus =
IF( [Actual Revenue] > 25000, [Actual Revenue] * 0.10, 0 )
```

```dax
-- FIXED: Iterate over visible regions and trigger Context Transition via [Actual Revenue]
Regional Bonus =
SUMX(
    VALUES( DimRegion[Region] ),
    IF( [Actual Revenue] > 25000, [Actual Revenue] * 0.10, 0 )
)
```

---

### 2. Why `RANKX()` Returns `1` on Every Row

```dax
-- BROKEN: Matrix row already filters DimProduct down to 1 row -> everyone ties for 1st place!
Product Rank = RANKX( DimProduct, [Total Revenue] )
```

```dax
-- FIXED (All products):
Product Rank =
RANKX( ALL( DimProduct[ProductName] ), [Total Revenue], , DESC, Dense )

-- FIXED (Respects external Category / Country slicers):
Product Rank Sliced =
RANKX( ALLSELECTED( DimProduct[ProductName] ), [Total Revenue], , DESC, Dense )
```

---

### 3. `CALCULATE` Overwriting a Row Filter vs. `KEEPFILTERS`

```dax
-- OVERWRITES row filter: Even the "Japan" matrix row displays USA revenue ($10,382)
USA Revenue Override =
CALCULATE( [Total Revenue], DimCustomer[Country] = "USA" )

-- INTERSECTS row filter: Only "USA" and Grand Total show $10,382; "Japan" returns BLANK()
USA Revenue Intersection =
CALCULATE( [Total Revenue], KEEPFILTERS( DimCustomer[Country] = "USA" ) )
```

---

### 4. `ALL` vs. `ALLSELECTED` for Percent of Total

```dax
-- Share of ALL categories (ignores category slicer; keeps Country/Year slicers)
Category Share (All) =
DIVIDE(
    [Total Revenue],
    CALCULATE( [Total Revenue], ALL( DimProduct[Category] ) )
)

-- Share of SELECTED categories (visible rows always sum to 100% under a category slicer)
Category Share (Selected) =
DIVIDE(
    [Total Revenue],
    CALCULATE( [Total Revenue], ALLSELECTED( DimProduct[Category] ) )
)
```

---

### 5. Weighted Average Unit Price vs. Plain `AVERAGE()`

```dax
-- BROKEN: Treats a 2-unit order and a 20-unit order with equal weight
Avg Unit Price Broken = AVERAGE( FactSales[UnitPrice] )

-- FIXED: Aggregate total revenue and total units first
Weighted Avg Unit Price =
DIVIDE( [Total Revenue], SUM( FactSales[Quantity] ) )
```

---

## Evaluation Context Cheat Table (PL-300 Must-Know)

| Mechanism | Created By | Propagates Across `1:*` Relationships? |
|---|---|---|
| **Row Context** | Calculated columns, `SUMX`, `AVERAGEX`, `FILTER`, `RANKX` | No (use `RELATED` / `RELATEDTABLE`) |
| **Filter Context** | Matrix headers, slicers, `CALCULATE`, `CALCULATETABLE` | Yes |
| **Context Transition** | Explicit `CALCULATE()` or calling any `[Measure]` inside an iterator | Yes (converts Row Context → Filter Context) |

---

## Free Study & Sandbox Links

- **PL-300 Interactive DAX Study Guide:** https://daxlens.qthink.ai/guides/pl-300-dax-practice-test?utm_source=github&utm_campaign=dax_bug_patterns
- **Free 15-Minute Timed DAX Screening Mock:** https://daxlens.qthink.ai/mock-interview?utm_source=github&utm_campaign=dax_bug_patterns
- **Free Local CSV / Excel DAX Sandbox (Zero Upload):** https://daxlens.qthink.ai/playground?utm_source=github&utm_campaign=dax_bug_patterns
- **Practice DAX on macOS (No Windows VM):** https://daxlens.qthink.ai/guides/practice-dax-on-mac?utm_source=github&utm_campaign=dax_bug_patterns

Contributions & additional real-world DAX bug patterns welcome via PR!
