# Formula guide

## Rules

1. **Live formulas, not pasted results.** If a number can be computed from other cells, write the formula. Never compute it in Python and type in the result.
2. **Each input appears once.** Tax rate, growth %, FX rate and similar go on Inputs, given a named range, and are referenced from there. There are no magic numbers inside formulas, except 0, 1, 12, 100 and the like.
3. **Lock references on purpose:** `$A$1` for a fixed input, `$A2` for "same column, any row" and `A$1` for a header row.
4. **Use the same formula along a row or column.** A formula that changes partway across a row is a bug waiting to happen. If one cell must differ, colour it and add a note.
5. **Cover ranges with room to grow**, for example `$E$2:$E$2000` instead of up to the last row today, so that new rows are included.
6. **Use IFERROR only around expected gaps** (lookup misses, divide by zero on empty months), and never to hide real mistakes. Give a meaningful fallback: 0, "" or "Not found".
7. **Split long formulas.** If a formula is over about 120 characters, use a helper column (or LET in Excel 365).
8. **Use named ranges for key inputs** (`Income`, `TaxRate`, `Scenario`). They make formulas read like sentences.
9. **Format dates and numbers instead of converting them to text.** Use TEXT() only for labels and sentences.
10. **Check it:** run `scripts/recalc_check.py`, which must report 0 errors.

## Compatibility levels

Ask which Excel the user has, or assume **Excel 2016+/Google Sheets compatible**.

| Need | Works everywhere (default) | Excel 365/2021 only |
|---|---|---|
| Lookup | `INDEX(ret, MATCH(key, keys, 0))` | `XLOOKUP(key, keys, ret, "Not found")` |
| 2-way lookup | `INDEX(tbl, MATCH(r, rows,0), MATCH(c, cols,0))` | `XLOOKUP(r, rows, XLOOKUP(c, cols, tbl))` |
| Conditional sum | `SUMIFS(sum, crit1, val1, crit2, val2)` | same |
| Count / average | `COUNTIFS`, `AVERAGEIFS` | same |
| Max / min if | `MAX(IF(...))` array, or `AGGREGATE(14,6,range/(cond),1)` | `MAXIFS`, `MINIFS` |
| Several conditions | nested `IF` | `IFS`, `SWITCH` |
| Top N list | `LARGE(range,k)` + INDEX/MATCH | `TAKE(SORT(...),N)` |
| Unique list | pivot or helper column | `UNIQUE(range)` |
| Filtered list | helper column + INDEX/SMALL | `FILTER(range, cond, "None")` |
| Join text | `A2&", "&B2` | `TEXTJOIN(", ",TRUE,range)` |
| Reuse a value | helper cell | `LET(x, ..., x*2)` |

When writing Excel 365 functions with openpyxl, add the future-function prefix so that Excel recognises them: `=_xlfn.XLOOKUP(...)`, `=_xlfn.MAXIFS(...)`, `=_xlfn.LET(...)`. Spilling functions (FILTER, UNIQUE, SORT, SEQUENCE) written by openpyxl can open with an `@` and show one value only. Avoid them in generated files unless the user will open and re-enter them, and prefer the "works everywhere" version.

## Formula cookbook

```text
Month key from a date            =DATE(YEAR(A2),MONTH(A2),1)          format mmm-yy
Financial year (India, Apr-Mar)  =IF(MONTH(A2)>=4,YEAR(A2),YEAR(A2)-1)&"-"&RIGHT(IF(MONTH(A2)>=4,YEAR(A2)+1,YEAR(A2)),2)
Quarter                          ="Q"&ROUNDUP(MONTH(A2)/3,0)
Working days                     =NETWORKDAYS(Start,End,Holidays)
Age / tenure in years            =DATEDIF(Birth,TODAY(),"y")
Days overdue                     =MAX(0,TODAY()-DueDate)
Variance and %                   =Actual-Budget    =IFERROR(Actual/Budget-1,0)
Month-on-month growth            =IFERROR(C5/B5-1,"")
Running total                    =SUM($B$2:B2)
Share of total                   =B2/SUM($B$2:$B$20)
Rank                             =RANK.EQ(B2,$B$2:$B$20,0)
Weighted score                   =SUMPRODUCT($B$1:$F$1,B2:F2)
Category budget lookup           =INDEX(BudgetAmt,MATCH(A2,BudgetCats,0))
Sum by category and month        =SUMIFS(Tx!$E:$E,Tx!$C:$C,$A5,Tx!$F:$F,B$4)
Count of status                  =COUNTIF(Status,"Done")
% complete                       =IFERROR(COUNTIF(Status,"Done")/COUNTA(Status),0)
Scenario pick                    =CHOOSE(MATCH(Scenario,{"Base","Upside","Downside"},0),C5,D5,E5)
GST split (India)                =IF(SameState,Amount*Rate/2,0)  (CGST, SGST)   =IF(SameState,0,Amount*Rate)  (IGST)
EMI / loan payment               =PMT(Rate/12,Years*12,-Principal)
CAGR                             =(End/Start)^(1/Years)-1
NPV / IRR                        =NPV(Rate,CF1:CFn)+CF0     =IRR(CF0:CFn)
Status sentence                  =IF(Var>=0,"On track: under by "&TEXT(Var,"#,##0"),"Over by "&TEXT(-Var,"#,##0"))
Clean text                       =TRIM(PROPER(A2))
Blank-safe divide                =IF(B2=0,"",A2/B2)
```

## Number formats (keys in `FMT`)

| Key | Shows | Use |
|---|---|---|
| inr | ₹12,34,567 (Indian lakh/crore grouping) | Positive INR amounts; negatives fall back to ₹#,##0 |
| inr_plain | ₹1,234,567 | INR with western grouping |
| usd / usd2 / eur / aud | $1,234 / $1,234.56 / €1,234 / A$1,234 | Other currencies |
| acct | 1,234 / (1,234) / - | Financial statements |
| pct | 12.3% | Rates and shares |
| neg_red | -1,234 in red | Variances |
| date / month | 18-Dec-2026 / Dec-26 | Dates |

Show units in the header ("Amount (₹)", "Revenue (₹ lakh)") rather than in every cell. For lakh or crore views, divide in a display column: `=B2/100000`.

## Common mistakes to catch

- SUM ranges that miss the last row, or that include their own total row.
- Mixed absolute and relative references after copying formulas across.
- Text-numbers (left-aligned numbers) that SUM ignores. Convert them with VALUE or write real numbers.
- Dates stored as text. Write real `date` objects.
- Percentages typed as 20 when 0.20 was meant.
- Hard-coded numbers on calculated sheets (`recalc_check.py` lists these).
- Merged cells inside data, which break sorting, filtering and lookups.
