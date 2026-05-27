# Excel Model Audit: sample-model.xlsx

Risk level: **high**

## Workbook Summary

| Metric | Count |
| --- | ---: |
| Sheets | 2 |
| Cells inspected | 27 |
| Formulas | 8 |
| Numeric cells | 6 |
| Text cells | 12 |
| Error cells | 1 |
| Likely hardcoded numeric inputs | 6 |
| Volatile formulas | 1 |
| External references | 1 |

## Sheet Findings

### Inputs

- Used range: `A1:B6`
- Cells: 10; formulas: 1; numeric: 3; text: 6; errors: 0
- Top formula functions: TODAY (1)
- Volatile formulas to review: B5
- Likely hardcoded inputs: B2, B3, B4

### Forecast

- Used range: `A1:E5`
- Cells: 17; formulas: 7; numeric: 3; text: 6; errors: 1
- External references to check: B4
- Likely hardcoded inputs: B1, C1, D1
- Error cells sampled: B5

## Cleanup Plan

1. Confirm workbook purpose, owner, and expected outputs before changing formulas.
2. Map sheets into inputs, calculations, outputs, and support tabs.
3. Resolve or document external links before handoff so the model is reproducible.
4. Review volatile formulas because they can slow recalculation and produce changing outputs.
5. Trace sampled error cells back to source formulas and inputs.
6. Label hardcoded numeric inputs and separate them from calculation areas.
7. Add a short change log and assumptions tab.
8. Create a cleaned copy, then automate only the repeatable import, refresh, and export steps.
