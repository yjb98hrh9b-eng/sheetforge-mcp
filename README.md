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

---

## Managed 24h Batch Audits & Commercial Integration (AutoOps Studio)

Need a turnkey 24-hour batch run, custom automation adapter, or zero-macro Excel deliverable built on top of this MIT tool?

**Custom CSV/JSON/PDF-to-Excel Zero-Macro Workbook Build**

| Fixed-Price Package | Included Deliverable (24h turnaround) |
|---|---|
| **Tier 1 — Clean Conversion ($29 / 24h)** | 1 CSV/JSON dataset converted into a styled, zero-macro formula `.xlsx` + HTML KPI summary. |
| **Tier 2 — Multi-Sheet Model ($49 / 24h)** | Up to 4 structured tabs with cross-sheet formulas, validation checks, and executive HTML brief. |
| **Tier 3 — Ops Dashboard ($129 / 24h)** | Automated Python/CSV-to-XLSX reporting pipeline + reusable template & verification tests. |

- **How ordering works (no upfront risk to either side):**
  1. Open a structured **[24h Commercial Service Request](https://github.com/yjb98hrh9b-eng/sheetforge-mcp/issues/new?template=commercial_service_request.yml)** or email **`24vivo@proton.me`** (`Subject: sheetforge-mcp — Tier`).
  2. Receive written scope confirmation + a locked invoice reference (`A-ORD-...`) supporting **`USDT (TRC20)`** directly or multi-chain **`USDC` (Base / Solana / Arbitrum / Polygon / Ethereum), `BTC`, `ETH`, `SOL`** via non-custodial settlement.
  3. **Custom production starts only after written scope agreement and verified prepayment.**
- **Disclosure:** AutoOps Studio is an async-only, AI-assisted engineering studio delivering deterministic, test-verified outputs (no voice/video calls; no legal/regulatory certification).

### Instant 1-Click Multi-Chain Checkout (Non-Custodial — ATLOS)

Pay directly in **`USDT` / `USDC` / `DAI` / `PYUSD` / `ETH` / `BNB`** (Ethereum, Base, Arbitrum, Polygon, BNB Smart Chain, and TRON where enabled — zero custodial account, direct non-custodial smart-contract checkout via ATLOS):

- **[Buy Ready-Made Pro Pack — $19 USD](https://atlos.io/payment/l8DStSFDkqNHIg)** (`A-SKU-SHEETFORGE-19`): SheetForge Multi-Tab Executive KPI Zero-Macro `.xlsx` Template Pack.
- **[Prepay 24h Managed Batch Audit / Custom Integration — $49 USD](https://atlos.io/payment/PJG7iyBjpEWLhE)** (`A-SKU-BATCH-49`): Confirm dataset/scope first via [Commercial Issue Form](https://github.com/yjb98hrh9b-eng/sheetforge-mcp/issues/new?template=commercial_service_request.yml) or `24vivo@proton.me` before custom production starts.
- After checkout completes, email your ATLOS Order/Tx reference to **`24vivo@proton.me`** (`Subject: A-SKU-SHEETFORGE-19 Delivery`) for instant pack fulfillment.
