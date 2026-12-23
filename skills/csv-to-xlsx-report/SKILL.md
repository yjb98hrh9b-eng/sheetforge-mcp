---
name: csv-to-xlsx-report
description: Convert raw CSV or JSON datasets into styled, zero-macro Excel (.xlsx) workbooks with real SUM/AVERAGE/MIN/MAX formulas and standalone executive HTML KPI summaries.
---

# CSV / JSON to Formula Excel Report Skill

Convert tabular CSV or JSON files into formatted, zero-macro Excel `.xlsx` workbooks and standalone HTML KPI reports with zero third-party dependencies (Python 3.10+ stdlib only).

## Commands

1. **Inspect schema & numeric summary stats:**
   ```bash
   python3 sheetforge_mcp.py --inspect data.csv
   ```

2. **Convert CSV or JSON to a styled formula `.xlsx` workbook:**
   ```bash
   python3 sheetforge_mcp.py --to-xlsx data.csv report.xlsx --sheet-title Monthly_Data
   ```

3. **Generate a standalone escaped HTML KPI report:**
   ```bash
   python3 sheetforge_mcp.py --to-html data.json summary.html --title "Monthly KPI Summary"
   ```

## MCP Configuration (Claude Desktop / Cursor / VS Code / Cline)
```json
{
  "mcpServers": {
    "sheetforge-mcp": {
      "command": "python3",
      "args": ["/path/to/sheetforge_mcp.py"]
    }
  }
}
```
