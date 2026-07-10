# Excel Formulas Practice — Future Vision Computers Institute

A set of three beginner/intermediate Microsoft Excel exercises focused on core spreadsheet skills: basic arithmetic formulas, `SUM`, `VLOOKUP`, conditional logic with `IF` (including nested `IF`), and `AVERAGE`. Each exercise ships as an unsolved workbook (starter file) and a fully solved workbook (answer key).

## Project Structure

```
.
├── q-1.xlsx              # Exercise 1 — starter file
├── q-1_Solution.xlsx     # Exercise 1 — solved
├── q-1.pdf                # Exercise 1 — instructions / letterhead
├── q-2.xlsx              # Exercise 2 — starter file
├── q-2_Solution.xlsx     # Exercise 2 — solved
├── q-2.pdf                # Exercise 2 — instructions / letterhead
├── q-3.xlsx              # Exercise 3 — starter file
├── q-3_Solution.xlsx     # Exercise 3 — solved
├── q-3.pdf                # Exercise 3 — instructions / letterhead
├── README.md
└── Project_Report.docx    # Full written report covering every exercise
```

## Exercises

### Exercise 1 — The Fernwood Art Center (`Session 2` sheet)
Calculates member/non-member enrollment fees for a set of adult art classes.

- **Member Fee** — `=Non-Member Fee * (1 - Member Discount)`
- **Total Fees Collected per class** — `=(Non-Member Enrollments * Non-Member Fee) + (Member Enrollments * Member Fee)`
- **Grand Total** — `SUM` of all classes' total fees

**Key skills:** basic cell references, percentage discount formulas, `SUM`.

### Exercise 2 — 2015 Sales Total By Quarter (`Sales` sheet)
Tracks each sales rep's quarterly sales, looks up their region, and flags whether they hit their annual sales goal.

- **Total** — `=SUM(Q1:Q4)` for each rep
- **Region** — `=VLOOKUP(Region Code, Region Lookup Table, 2, FALSE)`
- **Status** — `=IF(Total >= Sales Goal, "GOOD", "BAD")`

**Key skills:** `SUM`, `VLOOKUP` with an absolute-referenced lookup table, `IF` logic, absolute vs. relative referencing (`$` locks).

### Exercise 3 — 2016 Employee Evaluations (`Scores` sheet)
Rates employees across five performance categories and converts their average score into a text rating.

- **Employee Average** — `=AVERAGE(Productivity:Writing Skills)`
- **Ratings** — nested `IF`:
  `=IF(Avg>=4.5,"Excellent",IF(Avg>=4,"Good",IF(Avg>=3.5,"AVERAGE",IF(Avg>=3,"Below Average","Bad"))))`
- **Category Averages** — `AVERAGE` down each column (Productivity, Work Quality, Initiative, Working Relations, Writing Skills)

**Key skills:** `AVERAGE`, multi-level nested `IF` logic, threshold-based rating systems.

## How to Use

1. Open a starter workbook (e.g. `q-1.xlsx`) and read the accompanying `q-N.pdf` for the task letterhead/context.
2. Fill in the required formulas in the highlighted/empty cells.
3. Compare your work against the matching `q-N_Solution.xlsx` file.
4. See [`Project_Report.docx`](./Project_Report.docx) for a full explanation of every formula and concept used across all three exercises.

## Tools Used

- Microsoft Excel (.xlsx format)
- Functions: `SUM`, `AVERAGE`, `IF`, nested `IF`, `VLOOKUP`, arithmetic/percentage formulas, absolute cell referencing (`$`)

## Author / Source

Prepared as coursework material for **Future Vision Computers Institute**, G-40, Navmangalam Complex, Citylight, J-9 High Street, Canal Road, Vesu.
