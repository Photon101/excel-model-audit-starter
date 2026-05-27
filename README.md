# Excel Model Audit Starter

Dependency-free Python tooling for reviewing Excel workbooks before cleanup,
handoff, or automation work.

It reads `.xlsx` files directly, identifies workbook structure, formulas,
external links, error cells, likely hardcoded numeric inputs, volatile
functions, and repeated formula patterns, then writes a concise Markdown report
and optional JSON evidence.

## Why This Exists

Financial and operating models often start as working spreadsheets, then become
hard to maintain after many rounds of edits. This starter gives a fast first
pass that helps answer:

- Which sheets drive the model?
- Where are the formulas concentrated?
- Are there external links or volatile formulas?
- Which cells look like hardcoded inputs?
- Where should cleanup, documentation, or automation start?

## Quick Start

```bash
python3 -m excel_model_audit examples/sample-model.xlsx --markdown out/report.md --json out/report.json
```

For the included generated sample:

```bash
python3 examples/make_sample_workbook.py
python3 -m excel_model_audit examples/sample-model.xlsx --markdown examples/sample-report.md
```

## Output

The Markdown report includes:

- workbook summary
- per-sheet cell, formula, numeric, text, and error counts
- external reference and volatile formula warnings
- likely hardcoded numeric inputs
- formula pattern inventory
- practical cleanup plan

## Notes

This is an audit and triage starter, not a full Excel calculation engine. It
does not execute formulas or infer business correctness. It gives a clean,
reviewable map of model structure and risk signals so a human can repair,
document, and automate the workbook faster.
