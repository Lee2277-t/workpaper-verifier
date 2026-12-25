# Workpaper Verifier

[中文说明](README.md) · **English** · [Release v1.1.0](https://github.com/Lee2277-t/workpaper-verifier/releases/tag/v1.1.0)

![Workpaper Verifier architecture](assets/workflow.svg)

Fast, offline CLI gate for verifying Excel audit workpapers (`.xlsx` / `.xlsm`) before delivery — checking formula preservation, VBA macros, Excel error values, truncated `SUM`/`SUBTOTAL` ranges, placeholder residuals, stale hardcoded years, trailing future dates, exact `Decimal` tie-outs, and optional EQ fixed-asset scan indexes.

Runs 100% locally with zero network calls and emits structured JSON plus exit code (`0` pass, `1` fail).

## Checks & Features

- **Formula preservation & VBA retention**: Compares delivered workbooks against original blank templates and flags lost/overwritten formulas or dropped `xl/vbaProject.bin`.
- **Error, `SUM`, placeholder, year & date guards**: Detects `#REF!`, `#DIV/0!`, `#VALUE!`, `#NAME?`, `#N/A`, `#NUM!`, `#NULL!`, `#SPILL!`, `#CALC!`, truncated `SUM` ranges, template placeholders, hardcoded old years, and trailing future dates.
- **Exact `Decimal` tie-outs (`--tieout`)**: Cent-accurate reconciliation rules across sheets without floating-point drift.
- **Batch verification (`verify-batch`)**: Supports `--dir` / `--manifest`, `--summary` compact anomaly JSON, and content-keyed in-batch template formula reuse (16 MiB template / 32 MiB memory budget).
- **EQ fixed-asset scan checks (`--eq-scans`)**: Matches directory or RAR attachments (requires 7-Zip) against EQ3/EQ4/EQ7-1/EQ7-2 sheets, checks vehicle dual-certificate pairs and duplicate hashes, with optional WinRT OCR/render-hash helper (`eq_ocr.ps1`).
- **Optional hygiene & SARIF (`--check-hygiene`, `--sarif`)**: Inspects OOXML zip entries directly for external workbook links, hidden/veryHidden sheets, volatile formulas (`NOW`/`TODAY`/`RAND`/`RANDBETWEEN`/`INDIRECT`/`OFFSET`), intra-sheet circular references, and hardcoded numeric constants inside formula columns, and exports SARIF 2.1.0 reports for CI code-scanning views.
- **Optional Windows Excel COM (`--recalc`, `--excel-daemon`)**: Batches contiguous date/amount writes and guards recalculation failures explicitly (`recalc_failed`).

## Quick Start

```powershell
python -m pip install -r requirements.txt

# Single workbook
python audit_verify.py verify `
  --delivered ".\out\workpaper.xlsx" `
  --template ".\templates\blank.xlsx" `
  --stale-year 2025 `
  --cutoff 2026-12-31

# Batch summary
python -B audit_verify.py verify-batch --manifest "jobs.json" --summary

# Run regression suite (139 tests)
python -m unittest discover -s tests -p "test_*.py"
```

## License

[MIT](LICENSE) © 2026 LeeConstantine
