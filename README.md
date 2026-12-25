# Weighted grade calculator

Calculate weighted course grades with Excel formulas and an optional VBA recalculation tool.

**Excel · VBA** · Project milestone March 2026

## Run locally

Open [Grades.xlsx](Grades.xlsx) in Excel. Edit the blue cells. The workbook works without macros.

## What to check

The starting grade is 90.5. Change the weights to total 95 and check the warning. To try VBA, use a separate macro-enabled copy, import Grades.bas and run RecalculateGrades with that copy active.

## Data flow

```mermaid
flowchart LR
  A["Scores and weights"] --> B["Weighted formulas"] --> C["Overall grade"]
```

## Validation

The workbook opens with a cached result of 90.5. The optional macro requires desktop Excel.

## Design decision

Weights can drift from 100. The workbook shows a warning for an invalid sum.

## Next step

Add a what-if table for target exam scores.

---

Standalone reconstruction using sample inputs. [Engineering portfolio](https://ryannguyen14-04.github.io/)
