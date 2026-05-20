# Excel Decon

Utilities and workbook artifacts for converting the Mudbath Decon estimation spreadsheet from Google Sheets to Excel.

## Contents

- `inputs/decon_google_export.xlsx` - Google Sheets `.xlsx` export used as the conversion source.
- `outputs/decon_excel_converted.xlsx` - Excel-compatible converted workbook.
- `scripts/convert_decon_xlsx.py` - OOXML conversion pass for Google-exported formulas.
- `scripts/report_formula_data.py` - Excel `Formula2` report formula definitions.
- `scripts/apply_formula2_patch.ps1` - Excel automation pass that writes dynamic-array formulas correctly.
- `scripts/inspect_xlsx.py` - Lightweight `.xlsx` inspection helper.

## Rebuild

From PowerShell:

```powershell
python .\scripts\convert_decon_xlsx.py .\inputs\decon_google_export.xlsx .\outputs\decon_excel_converted.xlsx
powershell -ExecutionPolicy Bypass -File .\scripts\apply_formula2_patch.ps1 -WorkbookPath .\outputs\decon_excel_converted.xlsx
```
