# sheetforge-mcp

Convert CSV or JSON into Excel workbooks and HTML reports locally. The generated spreadsheets use formulas without macros.

[Technical documentation](https://yjb98hrh9b-eng.github.io/sheetforge-mcp/) · [MIT license](LICENSE)

> MIT open-source technical documentation and offline demo only. This GitHub Pages site does not host a storefront, process orders, or facilitate payments. AI-assisted automated engineering workflow.

## Tools Included (MIT)
| Tool | Purpose |
|---|---|
| `inspect_tabular_schema` | Infers column types, null counts, and `sum`/`average`/`min`/`max` stats for CSV or JSON datasets |
| `csv_to_formula_xlsx` | Builds a 2-sheet styled `.xlsx` workbook (`01_Executive_Summary` with real Excel `COUNTA`/`SUM`/`AVERAGE`/`MIN`/`MAX` formulas + frozen `Source_Data`) |
| `json_to_formula_xlsx` | Flattens JSON arrays of objects into the same styled formula `.xlsx` workbook |
| `generate_html_kpi_summary` | Generates a standalone XSS-escaped HTML KPI summary dashboard |

## Quick Start (Zero Dependencies — Python 3.10+)
```json
{
  "mcpServers": {
    "sheetforge-mcp": {
      "command": "python3",
      "args": ["/absolute/path/to/sheetforge_mcp.py"]
    }
  }
}
```

```bash
python3 sheetforge_mcp.py --self-test
python3 sheetforge_mcp.py --to-xlsx sales.csv report.xlsx
python3 sheetforge_mcp.py --to-html sales.csv report.html --title "Monthly KPI"
python3 test_sheetforge.py
```

Includes open-standard Agent Skill: [`skills/csv-to-xlsx-report/SKILL.md`](./skills/csv-to-xlsx-report/SKILL.md).
