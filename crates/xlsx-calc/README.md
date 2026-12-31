# betteroffice-xlsx-calc

The formula engine: lexer → parser → `Expr` AST → tree-walking evaluator, plus
per-formula reference extraction and dependency tracking. It reads cells
exclusively through `xlsx_model::CellProvider`.

Written spec-first from ECMA-376 Part 1 §18.17 and public Excel function
semantics. No GPL/AGPL or proprietary spreadsheet source was consulted.

## Architecture

- `lexer.rs` / `parser.rs`: source → position-tagged tokens → `Expr`.
- `eval.rs`: the evaluator and coercion machinery (`to_number`, `to_text`,
  `to_bool`, `cmp_values`), range/`Area` access, and error propagation. It owns
  no functions; `Expr::FuncCall` carries a `Func` interned at parse time and
  dispatches via `Func::call`.
- `functions/`: the builtin library. `mod.rs` holds the name → `Func` registry
  (`resolve`), the `Func` → implementation dispatch (`Func::call`), and shared
  argument collectors; one module per category
  (`math`, `stats`, `text`, `datetime`, `logical`, `lookups`, `info`) plus
  `criteria.rs` (the shared Excel criteria-string parser and the *IF/*IFS
  driver).

Every builtin has the signature `fn(&[Expr], &EvalContext) -> CellValue` and
receives its arguments **unevaluated**, so control-flow functions (`IF`, `IFS`,
`SWITCH`, `IFERROR`, `IFNA`, `CHOOSE`) evaluate only the branches they take.

Whole-column references (`S:V`, `$S:$V`, `'Data Sheet'!S:V`) retain their anchors
and full-height dependencies. Lookups read cells on demand; the existing
evaluation limits still apply to large scans and aggregates.

## Registry

Function names resolve **case-insensitively** (`sum`, `SUM`, `Sum` are one
function). Aliases map to a single implementation: `CONCAT`/`CONCATENATE`,
`MODE`/`MODE.SNGL`, `STDEV`/`STDEV.S`, `STDEVP`/`STDEV.P`, `VAR`/`VAR.S`,
`VARP`/`VAR.P`, `RANK`/`RANK.EQ`, `FORECAST`/`FORECAST.LINEAR`.

## Supported functions

### Math

| Name | Notes / deviations |
|---|---|
| `SUM` | Numeric cells only from references; literals coerce; errors propagate. |
| `SUMIF(range, criteria, [sum_range])` | `sum_range` is anchored at its top-left with the criteria shape. |
| `SUMIFS(sum_range, crit_range, crit, …)` | All ranges must share dimensions. An error in a matching cell comes through, as in `SUMIF`, `AVERAGEIF(S)`, `MAXIFS` and `MINIFS`; a criterion that names an error, such as `"<>#N/A"`, compares with it. |
| `SUMPRODUCT(array1, [array2], …)` | Element-wise product summed; non-numeric cells = 0; arrays must match length. |
| `MMULT(array1, array2)` | `cols(array1)` must equal `rows(array2)`. A blank, logical or text cell of a referenced operand gives `#VALUE!`; a computed operand reads them as numbers. `MMULT`, `SERIESSUM` and `INDEX` read an array constant such as `{1,2;3,4}` whole when the call is the whole formula of an ordinary cell, not of an array formula, its other arguments are numbers, cells or operators over them (for `MMULT` also a range or a second constant) and the places of `INDEX` are 1 or more, both of them for a constant with several rows and columns; in other places nothing changes. Returns the whole product as an array (see Dynamic arrays). |
| `PRODUCT` | No numbers → 0. |
| `ABS`, `SIGN` | none |
| `ROUND` | Half away from zero. |
| `ROUNDUP` / `ROUNDDOWN` | Directional (away from / toward zero), at fifteen digits. |
| `MROUND(n, m)` | Nearest multiple, half away from zero; opposite signs → `#NUM!`; `m=0` → 0. |
| `CEILING(n, s)` / `FLOOR(n, s)` | Multiple of `s`, counted at fifteen digits; positive `n` with negative `s` → `#NUM!`; `s=0` → 0, for `FLOOR` `#DIV/0!` unless `n` is 0. |
| `INT` | Floor, at fifteen digits below 10^14. |
| `TRUNC(n, [digits])` | Toward zero, at fifteen digits. |
| `MOD(n, d)` | Sign follows divisor; `d=0` → `#DIV/0!`. |
| `POWER`, `SQRT`, `EXP` | Non-finite result → `#NUM!`; `POWER(0,0)` and `0^0` → `#NUM!`; a negative power that is too large, such as `0^-1` → `#DIV/0!`; an odd root of a negative number is negative, `(-8)^(1/3)` is -2; `SQRT` of a negative → `#NUM!`. |
| `LN`, `LOG10`, `LOG(n, [base])` | Non-positive input → `#NUM!`; `LN`/`LOG10` use the dedicated libm routine. |
| `PI` | none |
| `TANH` | Hyperbolic tangent. |
| `RANDBETWEEN(bottom, top)` | Volatile. `bottom > top` → `#NUM!`; draws from `ceil(bottom)..=floor(top)`; an empty span yields `ceil(bottom)`. |
| `RAND()` | Volatile. Uniform over `[0, 1)` from the same seeded stream as `RANDBETWEEN`. |
| `GCD`, `LCM` | Arguments truncate and blanks read as 0; a negative argument, or a value or `LCM` result at or past 2^53 → `#NUM!`. |
| `EVEN`, `ODD` | Round away from zero to the nearest even or odd integer, negatives included: `EVEN(-1)` = -2, `ODD(-2)` = -3, `ODD(0)` = 1. |
| `FACT`, `COMBIN` | Arguments truncate; a negative argument (or `COMBIN` number < chosen) → `#NUM!`. |

### Statistics

| Name | Notes / deviations |
|---|---|
| `AVERAGE` | No numbers → `#DIV/0!`. |
| `COUNT` / `COUNTA` / `COUNTBLANK` | Numeric / non-empty / empty-or-`""`. |
| `COUNTIF`, `COUNTIFS` | Criteria via the shared parser. |
| `AVERAGEIF(range, criteria, [avg_range])`, `AVERAGEIFS` | No matches → `#DIV/0!`. |
| `MIN` / `MAX` | No numbers → 0. |
| `MEDIAN` | none |
| `MODE` (`MODE.SNGL`) | Earliest-appearing value wins ties; no repeats → `#N/A`. |
| `STDEV`/`STDEV.S`, `STDEVP`/`STDEV.P` | Sample needs ≥2 values, population ≥1, else `#DIV/0!`. |
| `VAR`/`VAR.S`, `VARP`/`VAR.P` | As above. |
| `LARGE(array, k)` / `SMALL(array, k)` | `k` out of range → `#NUM!`. |
| `RANK`/`RANK.EQ(n, ref, [order])` | Order 0/omitted = descending; ties share the best rank; absent → `#N/A`. |
| `RANK.AVG(n, ref, [order])` | As `RANK`, but ties share the average of their ranks. |
| `FORECAST`/`FORECAST.LINEAR(x, known_y, known_x)` | Least-squares line at `x`; `known_x` without variance → `#DIV/0!`. |

### Text

| Name | Notes / deviations |
|---|---|
| `LEN`, `UPPER`, `LOWER`, `TRIM` | `TRIM` collapses runs of the ASCII space only. |
| `LEFT`/`RIGHT(text, [n])`, `MID(text, start, count)` | 1-based; positions counted in Unicode scalar values (see below). |
| `FIND` / `SEARCH` | `FIND` case-sensitive, `SEARCH` case-insensitive and with wildcards; not found → `#VALUE!`. |
| `SUBSTITUTE(text, old, new, [instance])` | Empty `old` returns the text unchanged. |
| `REPLACE(old, start, count, new)` | Positional. |
| `REPT`, `EXACT`, `PROPER`, `CLEAN` | `CLEAN` strips control characters. |
| `T` | Text passes through, everything else → `""`. |
| `CHAR(n)` / `CODE(text)` | `CHAR` for code points 1..=255; `CODE` returns the first char's code point (Unicode). |
| `VALUE`, `NUMBERVALUE(text, [dec], [grp])` | `VALUE` handles a trailing `%`. |
| `TEXT(value, format)` | Formats through the number-format interpreter, dates in the workbook's date system. A negative number that rounds to 0 has no sign. |
| `FIXED(n, [decimals], [no_commas])` | Rounds half away from zero (left of the point for negative `decimals`); `decimals` > 127 → `#VALUE!`. |
| `TEXTJOIN(delim, ignore_empty, …)` | `ignore_empty` also skips empty strings; ranges flatten row-major. |
| `CONCAT` / `CONCATENATE` | Ranges flatten row-major. |

### Date & time

| Name | Notes / deviations |
|---|---|
| `DATE(y, m, d)` | Months roll into years, day is an offset (overflow rolls); years 0..=1899 → `1900+y`; result < 1 → `#NUM!`. |
| `YEAR` / `MONTH` / `DAY` | Serial < 0 → `#NUM!`; serial 0 renders as 1900-01-00. |
| `WEEKDAY(serial, [type])` | Types 1 (default), 2, 3, and 11..17. |
| `EDATE` / `EOMONTH(start, months)` | `EDATE` clamps the day to the target month length. |
| `TODAY` / `NOW` | Read `ctx.now_serial`; absent clock keeps the cell's cached result, or returns `#VALUE!` when there is none. |
| `HOUR` / `MINUTE` / `SECOND` | Time portion rounded to the nearest second, also of a date and time written as text; serial < 0 → `#NUM!`. |
| `TIME(h, m, s)` | Fraction of a day in [0, 1), whole days left out. Each part goes down to a whole number; one over 32767 or a time below 0 → `#NUM!`. |
| `DATEVALUE` / `TIMEVALUE` | Read a date, a time or both; the half that is missing is 0. A time from 24:00 on moves the date. |
| `DATEDIF(start, end, unit)` | Units `Y`, `M`, `D`, `YM`, `YD`, `MD`; `end < start` or another unit → `#NUM!`. `YD` is the whole months of `YM`, counted on from the start, and the days of `MD`. |

Serial ↔ calendar math is the Excel **1900 system including the deliberate leap
bug** (serial 60 = the phantom 1900-02-29), matching `xlsx_model::date`. The
workbook's date system reaches the evaluator as `EvalContext::date_system`, and
`TEXT` formats dates in it.

### Logical

| Name | Notes |
|---|---|
| `IF(cond, then, [else])` | Omitted else → `FALSE`. |
| `IFERROR(v, fallback)` | Fallback replaces any error. |
| `IFNA(v, fallback)` | Fallback replaces only `#N/A`. |
| `IFS(cond, val, …)` | First true condition; none → `#N/A`. |
| `SWITCH(expr, match, result, …, [default])` | Trailing odd argument is the default; no match/default → `#N/A`. |
| `AND` / `OR` / `NOT` / `XOR` | Blanks/text ignored; at least one logical required. |

### Lookup & reference

| Name | Notes / deviations |
|---|---|
| `VLOOKUP` / `HLOOKUP(value, table, index, [range_lookup])` | `range_lookup` defaults to TRUE (approximate on a sorted first column/row); FALSE reads wildcards in a text value; a blank value is 0; index out of range → `#REF!`. In an ordinary cell the table may be a list in braces, with one value for every other argument; so may the list of `XMATCH`. |
| `MATCH(value, area, [type])` | Types 1 (default, ascending), 0 (exact, with wildcards in a text value), -1 (descending). A blank value is 0. |
| `INDEX(area, row, [col])` | Single-row/column areas accept one index, or 0 or none for the other; out of range → `#REF!`, negative → `#VALUE!`. |
| `OFFSET(reference, rows, cols, [height], [width])` | Returns a reference, so it feeds the area-taking functions. Sizes default to the reference's own; a negative size extends back from the shifted corner; a zero size or a rectangle off the sheet → `#REF!`. A multi-cell result in scalar context is `#VALUE!` (see below). |
| `XLOOKUP(value, lookup, return, [if_not_found], [match_mode], [search_mode])` | Exact, next smaller, next larger or wildcard, from the first or the last value. The binary search modes read every value, so unsorted data is found too. |
| `CHOOSE(index, …)` | Only the chosen argument is evaluated. |
| `TRANSPOSE(array)` | Swaps rows and columns of an array or range; blanks transpose to `0`. |
| `ROW` / `COLUMN([ref])` | The reference's top-left position; with no reference, the calling cell's own. |
| `ROWS` / `COLUMNS(area)` | Dimension counts; the area is required. |

### Information

| Name | Notes |
|---|---|
| `ISBLANK`, `ISNUMBER`, `ISTEXT`, `ISLOGICAL` | Type predicates; never propagate errors. |
| `ISERROR`, `ISERR`, `ISNA` | `ISERR` excludes `#N/A`. |
| `NA` | The `#N/A` literal. |
| `N` | Numbers/bools → numbers, text → 0, errors pass through. |

### Dynamic arrays

Array-aware evaluation covers `SEQUENCE`, `FILTER`, `SORT`, `SORTBY`,
`UNIQUE`, `TRANSPOSE`, `MMULT`, `LINEST`, `TREND`, `FREQUENCY`, `TAKE`,
`DROP`, `EXPAND`, `CHOOSEROWS`, `CHOOSECOLS`, `HSTACK`, `VSTACK`, `TOCOL`,
`TOROW`, `WRAPROWS`, `WRAPCOLS`, `TEXTSPLIT`, `XLOOKUP`, `XMATCH`, `INDEX`,
`LET`, `LAMBDA`, `MAP`, `REDUCE`, `SCAN`, `BYROW`, `MAKEARRAY`, plus element-wise
`IF`, `IFERROR`, `IFNA` and the aggregates that read arrays (`SUM`,
`SUMPRODUCT`, `AVERAGE`, `COUNT`, `COUNTA`, `MIN`, `MAX`, `PRODUCT`,
`TEXTJOIN`, `CONCAT`).

## Criteria strings

Shared by the *IF/*IFS family (`criteria.rs`). A criterion is an optional
leading comparison (`>=`, `<=`, `<>`, `>`, `<`, `=`) followed by a value; with
no operator the comparison is equality. Numeric-looking values and dates that
name their year compare as numbers: equality also finds a number written as
text, which `<>` finds as well, and `<` and `>` find only numbers. A sign
other than `=` and `<>` without a value finds nothing. `TRUE` and `FALSE` find truth values, which are
neither 1 and 0 nor texts. `""` finds blank cells and empty texts, `"="` only
blank cells. Everything else compares as case-insensitive text. For `=`/`<>` the
text may contain the wildcards `*` (any run) and `?` (any single character),
with `~` escaping a literal `*`, `?`, or `~`.

## Evaluation behavior

- **Text positions** count Unicode scalar values.
- **`RANDBETWEEN`** draws from
  `EvalContext::rand_seed`: pin it before the first draw and the sequence
  replays exactly. Left `None`, each context takes a fresh stream from a
  process-local counter, so sibling cells differ and every recalc re-draws,
  while a process that evaluates in the same order replays the same draws.
  Volatility itself is handled generically by the dependency graph.
- **`TODAY` / `NOW`** return `#VALUE!` when no clock is injected via
  `EvalContext::with_now`.
- **Calls the engine cannot answer** are listed in
  `RecalcResult::unevaluated_cells` with the function names, and no handler
  answers for them: what Excel returned is unknown, so `IFERROR`'s answer is
  too. A function no offline engine can run (`WEBSERVICE`, `RTD`, the `CUBE`
  family, `_xll.`) is `#VALUE!` to a handler and its cell is never written. Any
  other name in call position is `#NAME?`: a typo, a VBA function, a named or
  `LET`-bound lambda, `[1]!Foo(..)`, `Sheet1!Foo(..)` or a function of a later
  Excel. The engine cannot tell these apart, so the cell keeps Excel's saved
  value; with none, its answer stands (`#NAME?`, or the handler's) and the cell
  is still listed. Readers of a kept value keep theirs and readers of an answer
  compute from it; both are listed. A name that is not called keeps plain
  `#NAME?`, which a handler may answer. After a sheet rename, a listed
  `Sheet1!Foo` shows the old sheet name until its next recalculation.
  `IFERROR(__xludf.DUMMYFUNCTION("…"), value)`, which Google Sheets exports for
  a call Excel does not have, gives the value when it is the whole formula of a
  cell and the value is a number, a text or a logical.
- **Array results** spill from a dynamic-array anchor into the cells beside
  it and report `#SPILL!` when an authored value or formula is in the way.
  Array evaluation is charged against the recalculation budget, and a formula
  that exceeds it keeps its cached value.
- **`ROW` / `COLUMN`** with no reference answer the calling cell's own position,
  which recalculation supplies.
- **`ROW` / `COLUMN` / `ROWS` / `COLUMNS` of a direct reference** are positional
  queries, not value reads, so they contribute no dependency edge: `ROW($X$1)`
  written in `$X$1` is not a cycle. A computed argument
  (`ROW(OFFSET(A1,B1,0))`) is still walked for the cells it reads. A defined
  name there is read for its place: the position cells of an `INDEX` or `OFFSET`
  and the choice of an `IF` or `CHOOSE` in its definition are dependencies, the
  cells it designates are not, and any other function in it is not followed.
- **`OFFSET` in scalar context** follows the evaluator's no-implicit-intersection
  rule: a multi-cell result is `#VALUE!`, exactly as a bare `A1:A5` would be.
- **`OFFSET`'s anchor** gives coordinates, never a value, so it is no more a
  dependency than the reference under `ROW`. A cell may offset from its own
  position without being a cycle.
- **`OFFSET`'s dependencies** are exact (the resolved rectangle is a graph edge)
  whenever its offsets and sizes are literal numbers over a literal anchor.
  When any of them is computed, the target is unknowable before evaluation, so
  the calling cell is marked volatile and re-evaluates on every recalc.
  Volatility guarantees the cell is never skipped.

Part of [BetterOffice](https://betteroffice.dev). Apache-2.0.
