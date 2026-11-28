# fifa-21-data-cleaning
# FIFA 21 Data Cleaning (Power Query)

Cleaning the messy FIFA 21 player dataset (18,979 players, 77 columns) into an analysis-ready table using Power Query (M language) in Excel.

## Project summary

| | |
|---|---|
| **Goal** | Turn the raw FIFA 21 data into a clean, consistent table ready for analysis and dashboards |
| **Tool** | Excel Power Query (M) |
| **Source** | Public FIFA 21 messy raw dataset (Kaggle) |
| **Rows** | 18,979 in, 18,979 out (no players lost) |
| **Approach** | Raw data kept untouched; every change is a repeatable Power Query step |

## Repository structure

```
fifa21-data-cleaning/
├── README.md
├── data/
│   ├── fifa21_raw_data_v2.csv      # original, untouched
│   └── fifa21_cleaned.xlsx         # final cleaned table
├── screenshots/                    # Applied Steps pane, before/after
└── docs/                           # optional: full write-up
```

## The problems and how I fixed them

| # | Step | Problem | Fix | Result |
|---|---|---|---|---|
| 1 | Import and encoding | Special characters (↓, ★, accents) loaded broken | Set file origin to 65001: Unicode (UTF-8) | Symbols and accents display correctly |
| 2 | Duplicates and data types | Possible duplicates; wrong types | Removed duplicates; profiled columns with Column quality / distribution; set types | No duplicate IDs found; no rows removed |
| 3 | Club | 18,742 names started with hidden line breaks | `Text.Trim(Text.Clean([Club]))` | Clean names, e.g. `FC Barcelona` |
| 4 | Height | 40 players in feet/inches, rest in cm | Custom column converting everything to cm | `Height_in_cm`, 155 to 206 |
| 5 | Weight | 40 players in lbs, rest in kg | Custom column converting everything to kg | `Weight_in_kg`, 50 to 110 |
| 6 | Star ratings (W/F, SM, IR) | Text like `3 ★` | Kept the digit, set to whole number | Numeric ratings 1 to 5 |
| 7 | Contract | One column mixed ranges, loans and "Free" | Split into status, start year, end year | Contracted 17,729, On Loan 1,013, Free 237 |
| 8 | Joined | Day-month-year text such as `01-07-2004` | Change type using locale English (UK) | Real dates (1998 to 2020) |
| 9 | Value, Wage, Release Clause | Text such as `€103.5M`, `€825K`, `€900` | One rule: K x 1,000, M x 1,000,000, no letter unchanged, `€0` to null | Whole numbers in euros; 0 mismatches against the raw data |
| 10 | Hits | Text with K (`1.6K`) | K x 1,000, set to number | Numeric column |

## Power Query (M) code

### Club
```
Text.Trim(Text.Clean([Club]))
```
`Text.Clean` removes invisible characters such as line breaks; `Text.Trim` removes spaces at the ends.

### Height_in_cm
```
try Number.From(Text.Replace([Height], "cm", ""))
otherwise Number.Round(
    (
        Number.From(Text.BeforeDelimiter([Height], "'")) * 12
        + Number.From(Text.Replace(Text.AfterDelimiter([Height], "'"), """", ""))
    ) * 2.54,
    0
)
```
First tries to read the value as centimetres. If that fails, it is feet and inches: feet x 12 + inches, then x 2.54, rounded.

### Weight_in_kg
```
if Text.EndsWith([Weight], "lbs")
then Number.Round(Number.From(Text.Replace([Weight], "lbs", "")) / 2.20462, 0)
else Number.From(Text.Replace([Weight], "kg", ""))
```
Pounds are divided by 2.20462 and rounded; kilograms just lose the unit.

### Star ratings (W/F, SM, IR)
```
Number.From(Text.Select([#"W/F"], {"0".."9"}))
```
`Text.Select` keeps only the digits, so `3 ★` becomes `3`. Repeated for each column.

### Contract_Status
```
if Text.Contains([Contract], "On Loan") then "On Loan"
else if [Contract] = "Free" then "Free"
else "Contracted"
```

### Contract_Start_Year
```
if Text.Contains([Contract], "~")
then Number.From(Text.Trim(Text.BeforeDelimiter([Contract], "~")))
else null
```

### Contract_End_Year
```
if Text.Contains([Contract], "~")
then Number.From(Text.Trim(Text.AfterDelimiter([Contract], "~")))
else null
```
Only rows with a `~` (such as `2004 ~ 2021`) are ranges. Loans and free agents have no contract years, so they are `null`.

### Value_EUR (same formula for Wage and Release Clause)
```
let t = Text.Trim(Text.Replace([Value], "€", "")) in
if t = "0" then null
else if Text.EndsWith(t, "M") then Number.Round(Number.FromText(Text.Start(t, Text.Length(t) - 1), "en-US") * 1000000, 0)
else if Text.EndsWith(t, "K") then Number.Round(Number.FromText(Text.Start(t, Text.Length(t) - 1), "en-US") * 1000, 0)
else Number.FromText(t, "en-US")
```
`€0` means "no data", so it becomes `null`. A trailing M or K is removed and the number scaled; no letter means the amount is already in euros.

### Hits
```
if [Hits] = null then null
else if Text.EndsWith([Hits], "K") then Number.From(Text.Start([Hits], Text.Length([Hits]) - 1)) * 1000
else Number.From([Hits])
```

## Validation

- Row count unchanged at 18,979; player IDs are unique.
- Value, Wage and Release Clause recalculated independently from the raw text: 0 mismatches.
- Null counts match the expected missing values: Value 248, Wage 237, Release Clause 1,261.
- Maximums are sensible: Value €185.5M, Wage €560K, Release Clause €203.1M.
- Total Stats equals the sum of the seven attribute categories in every row.
- Overall rating never exceeds potential.

## Lessons learned

1. **Fix the problem at the source text.** A first attempt turned about half of Value and Release Clause into blanks (9,431 and 8,088 rows) without any error. A size cutoff cannot tell `€500` from `€500K`; the original text can.
2. **Count nulls after every type change.** A sudden jump means rows were silently lost.
3. **One unit per column**, and say which unit in the column name.
4. **Choose a type by meaning.** A year is a whole number, a full day-month-year is a date.
5. **Missing is not zero.** `€0` here means no data, so it is stored as `null`.
<img width="1358" height="870" alt="fifa pg1" src="https://github.com/user-attachments/assets/cd59a43a-deaa-4d25-aada-94410cdab832" />
<img width="1333" height="770" alt="fifa pg2" src="https://github.com/user-attachments/assets/f708540d-59e0-4166-876d-50eec41794ca" />
<img width="1285" height="759" alt="fifa pg3" src="https://github.com/user-attachments/assets/b62776cd-91ba-481d-9fed-77a2d20017fd" />




