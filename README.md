# sheetforge-mcp

**Zero-Dependency MCP Server & CLI: Raw CSV / JSON → Styled, Zero-Macro Formula Excel (`.xlsx`) Workbooks & Executive HTML KPI Reports**

[![Storefront](https://img.shields.io/badge/Docs%20%26%20Pro-GitHub%20Pages-0ea5e9)](https://yjb98hrh9b-eng.github.io/sheetforge-mcp/)
[![Protocol](https://img.shields.io/badge/MCP-stdio%20JSON--RPC%202.0-7c3aed)](./sheetforge_mcp.py)
[![License](https://img.shields.io/badge/License-MIT-blue)](./LICENSE)

> **Transparent Studio Disclosure:** Built and maintained by **SheetForge Automated Studio** (an AI-assisted automated engineering workflow). Runs 100% locally offline — zero external packages, zero uploads, zero macros.

## Tools Included (MIT Open Core)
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

## Optional Express Conversion & Custom Reporting Packs
Live storefront: **[https://yjb98hrh9b-eng.github.io/sheetforge-mcp/](https://yjb98hrh9b-eng.github.io/sheetforge-mcp/)**

| SKU | Deliverable | Price (USDT TRC20) | Order |
|---|---|---:|---|
| `SF-CONV-03` | **Express CSV/JSON → Executive `.xlsx` + HTML Conversion** (preview first!) | **$3** | [Order $3 Conversion](https://github.com/yjb98hrh9b-eng/sheetforge-mcp/issues/new?template=01_express_3.yml) |
| `SF-PRO-19` | **SheetForge Pro Multi-Sheet Template Pack** (KPI, P&L, Variance & Inventory zero-macro workbooks) | **$19** | [Claim $19 Pro Pack](https://github.com/yjb98hrh9b-eng/sheetforge-mcp/issues/new?template=02_pro_19.yml) |
| `SF-PIPE-79` | **24–48h Custom Automated Reporting Pipeline** (scheduled CSV/API → `.xlsx` + HTML) | **$79** | [Order $79 Pipeline](https://github.com/yjb98hrh9b-eng/sheetforge-mcp/issues/new?template=03_custom_79.yml) |

### Official Checkout Rail
- **Asset / Network:** `USDT` on **TRON (`TRC20`)** only
- **Official Contract:** `TR7NHqjeKQxGTCi8q8ZY4pL8otSzgjLj6t`
- **Receiving Address:** `TAorvWoGSp28P47ANHbsVFQmMgEgPP4xC4`
- Verified strictly read-only on-chain. Screenshots are never accepted.

## Sister Open-Core Tools
- [cleanroom-guard-mcp](https://github.com/yjb98hrh9b-eng/cleanroom-guard-mcp) — Offline DLP, prompt-injection, Git index & Office XML scanner
- [tron-usdt-mcp](https://github.com/yjb98hrh9b-eng/tron-usdt-mcp) — Watch-only TRON & USDT (TRC20) payment verification MCP server
- [trc20-ops-toolkit](https://github.com/yjb98hrh9b-eng/trc20-ops-toolkit) — Browser Base58Check validator, CLI & B2B Excel suites
