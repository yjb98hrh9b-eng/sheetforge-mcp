#!/usr/bin/env python3
"""sheetforge-mcp: Zero-dependency CSV/JSON -> Formula Excel (.xlsx) & HTML KPI MCP server + CLI.

Features:
- Generates valid, styled, zero-macro OOXML .xlsx workbooks (stdlib zipfile only).
- Automatically builds an Executive Summary sheet with real Excel SUM/AVERAGE/MIN/MAX formulas.
- Generates standalone escaped HTML KPI summary reports.
- Runs 100% locally offline with zero external dependencies.
"""

from __future__ import annotations

import argparse
import csv
import html
import json
import re
import sys
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import Any
from xml.sax.saxutils import escape

SERVER_NAME = "sheetforge-mcp"
SERVER_VERSION = "1.0.0"
PROTOCOL_VERSION = "2024-11-05"
_INVALID_XML_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")


@dataclass
class _Formula:
    expr: str
    cached: float | int | str | None = None
    style: int = 3


def _clean_text(val: Any) -> str:
    return _INVALID_XML_RE.sub("", "" if val is None else str(val))


def _col_letter(idx_1based: int) -> str:
    out = []
    n = idx_1based
    while n > 0:
        n, rem = divmod(n - 1, 26)
        out.append(chr(65 + rem))
    return "".join(reversed(out))


def _try_float(val: Any) -> float | None:
    if isinstance(val, bool) or val is None:
        return None
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip().replace(",", "")
    if not s or s.startswith(("+", "0")) and len(s) > 1 and "." not in s and not s.startswith("0."):
        return None
    try:
        return float(s)
    except ValueError:
        return None


def _cell_xml(row_idx: int, col_idx: int, raw: Any, default_style: int = 0) -> str:
    ref = f"{_col_letter(col_idx)}{row_idx}"
    if isinstance(raw, _Formula):
        f_expr = escape(_clean_text(raw.expr).lstrip("="))
        v_tag = f"<v>{escape(_clean_text(raw.cached))}</v>" if raw.cached is not None else ""
        t_attr = ' t="str"' if isinstance(raw.cached, str) else ""
        return f'<c r="{ref}" s="{raw.style}"{t_attr}><f>{f_expr}</f>{v_tag}</c>'
    if raw is None or raw == "":
        return f'<c r="{ref}" s="{default_style}"/>'
    if isinstance(raw, bool):
        return f'<c r="{ref}" s="{default_style}" t="b"><v>{1 if raw else 0}</v></c>'
    if isinstance(raw, (int, float)):
        return f'<c r="{ref}" s="{default_style}"><v>{raw}</v></c>'
    txt = escape(_clean_text(raw))
    preserve = ' xml:space="preserve"' if (txt.startswith(" ") or txt.endswith(" ") or "\n" in txt) else ""
    return f'<c r="{ref}" s="{default_style}" t="inlineStr"><is><t{preserve}>{txt}</t></is></c>'


def _styles_xml() -> str:
    return """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <numFmts count="1">
    <numFmt numFmtId="164" formatCode="#,##0.00"/>
  </numFmts>
  <fonts count="3">
    <font><sz val="10"/><color rgb="FF1F2937"/><name val="Calibri"/></font>
    <font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>
    <font><b/><sz val="10"/><color rgb="FF0F172A"/><name val="Calibri"/></font>
  </fonts>
  <fills count="4">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF1E3A5F"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFF1F5F9"/><bgColor indexed="64"/></patternFill></fill>
  </fills>
  <borders count="2">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border>
      <left style="thin"><color rgb="FFCBD5E1"/></left>
      <right style="thin"><color rgb="FFCBD5E1"/></right>
      <top style="thin"><color rgb="FFCBD5E1"/></top>
      <bottom style="thin"><color rgb="FFCBD5E1"/></bottom>
      <diagonal/>
    </border>
  </borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="4">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="2" fillId="3" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>
    <xf numFmtId="164" fontId="0" fillId="0" borderId="1" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
  </cellXfs>
  <cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>"""


def _safe_sheet_name(name: str) -> str:
    cleaned = re.sub(r"[\[\]:*?/\\]", "_", name).strip()
    return (cleaned or "Sheet")[:31]


def _sheet_xml(rows: list[list[Any]], col_widths: list[float]) -> str:
    max_cols = max((len(r) for r in rows), default=1)
    widths = col_widths if len(col_widths) >= max_cols else [18.0] * max_cols
    cols_xml = "".join(f'<col min="{i}" max="{i}" width="{widths[i-1]:.1f}" customWidth="1"/>' for i in range(1, max_cols + 1))
    row_xml = []
    for r_idx, row in enumerate(rows, start=1):
        is_hdr = r_idx == 1
        ht = ' ht="24" customHeight="1"' if is_hdr else ""
        cells = "".join(_cell_xml(r_idx, c_idx, val, default_style=1 if is_hdr else 0) for c_idx, val in enumerate(row, start=1))
        row_xml.append(f'<row r="{r_idx}"{ht}>{cells}</row>')
    last_col = _col_letter(max_cols)
    last_row = max(len(rows), 1)
    autofilter = f'<autoFilter ref="A1:{last_col}{last_row}"/>' if len(rows) > 1 else ""
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>'
        f'<cols>{cols_xml}</cols><sheetData>{"".join(row_xml)}</sheetData>{autofilter}</worksheet>'
    )


def _write_xlsx(out: Path, sheets: list[dict[str, Any]]) -> None:
    out.parent.mkdir(parents=True, exist_ok=True)
    overrides = "".join(
        f'<Override PartName="/xl/worksheets/sheet{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        for i in range(1, len(sheets) + 1)
    )
    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
        f"{overrides}</Types>"
    )
    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        "</Relationships>"
    )
    sheet_tags = "".join(f'<sheet name="{escape(_safe_sheet_name(s["name"]))}" sheetId="{i}" r:id="rId{i}"/>' for i, s in enumerate(sheets, start=1))
    workbook_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        f"<sheets>{sheet_tags}</sheets></workbook>"
    )
    wb_rels_items = "".join(
        f'<Relationship Id="rId{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{i}.xml"/>'
        for i in range(1, len(sheets) + 1)
    )
    wb_rels_items += f'<Relationship Id="rId{len(sheets)+1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
    wb_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        f"{wb_rels_items}</Relationships>"
    )
    with zipfile.ZipFile(out, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types)
        zf.writestr("_rels/.rels", root_rels)
        zf.writestr("xl/workbook.xml", workbook_xml)
        zf.writestr("xl/_rels/workbook.xml.rels", wb_rels)
        zf.writestr("xl/styles.xml", _styles_xml())
        for i, s in enumerate(sheets, start=1):
            zf.writestr(f"xl/worksheets/sheet{i}.xml", _sheet_xml(s["rows"], s["col_widths"]))


def _load_records(file_path: str) -> tuple[list[str], list[dict[str, Any]]]:
    p = Path(file_path).expanduser()
    if not p.exists() or not p.is_file():
        raise FileNotFoundError(f"Input file not found: {file_path}")
    ext = p.suffix.lower()
    if ext == ".csv":
        with p.open("r", encoding="utf-8-sig", newline="") as fh:
            reader = csv.DictReader(fh)
            headers = list(reader.fieldnames or [])
            rows = [dict(r) for r in reader]
        return headers, rows
    if ext == ".json":
        data = json.loads(p.read_text(encoding="utf-8"))
        if isinstance(data, dict):
            # Support common wrapper key containing a list of objects
            for v in data.values():
                if isinstance(v, list):
                    data = v
                    break
        if not isinstance(data, list) or not all(isinstance(x, dict) for x in data):
            raise ValueError("JSON input must be an array of objects (or an object wrapping one).")
        headers: list[str] = []
        norm_rows: list[dict[str, Any]] = []
        for obj in data:
            flat: dict[str, Any] = {}
            for k, v in obj.items():
                if k not in headers:
                    headers.append(k)
                flat[k] = json.dumps(v) if isinstance(v, (dict, list)) else v
            norm_rows.append(flat)
        return headers, norm_rows
    raise ValueError(f"Unsupported file type '{ext}'. Expected .csv or .json.")


def _profile(headers: list[str], rows: list[dict[str, Any]]) -> list[dict[str, Any]]:
    stats: list[dict[str, Any]] = []
    for h in headers:
        nums = []
        nulls = 0
        for r in rows:
            val = r.get(h)
            if val is None or str(val).strip() == "":
                nulls += 1
                continue
            fv = _try_float(val)
            if fv is not None:
                nums.append(fv)
        is_num = len(nums) > 0 and len(nums) == (len(rows) - nulls)
        entry: dict[str, Any] = {
            "column": h,
            "type": "numeric" if is_num else "text",
            "non_empty": len(rows) - nulls,
            "empty_count": nulls,
        }
        if is_num:
            entry.update({
                "sum": round(sum(nums), 4),
                "average": round(sum(nums) / len(nums), 4),
                "min": round(min(nums), 4),
                "max": round(max(nums), 4),
            })
        stats.append(entry)
    return stats


def inspect_tabular_schema(file_path: str) -> dict[str, Any]:
    """Inspect columns, inferred types, nulls, and numeric summary stats for a CSV or JSON file."""
    try:
        headers, rows = _load_records(file_path)
        return {
            "ok": True,
            "file": Path(file_path).name,
            "row_count": len(rows),
            "column_count": len(headers),
            "columns": _profile(headers, rows),
        }
    except Exception as exc:
        return {"ok": False, "error": str(exc)}


def _build_formula_workbook(input_path: str, output_xlsx_path: str, sheet_title: str = "Source_Data") -> dict[str, Any]:
    headers, rows = _load_records(input_path)
    if not headers:
        return {"ok": False, "error": "EMPTY_SCHEMA: no columns detected."}
    stats = _profile(headers, rows)
    data_sheet_name = _safe_sheet_name(sheet_title or "Source_Data")
    last_row = len(rows) + 1

    data_rows: list[list[Any]] = [headers]
    for r in rows:
        row_out = []
        for h, st in zip(headers, stats):
            val = r.get(h)
            if st["type"] == "numeric":
                fv = _try_float(val)
                row_out.append(fv if fv is not None else "")
            else:
                row_out.append("" if val is None else str(val))
        data_rows.append(row_out)

    summary_rows: list[list[Any]] = [["Metric / Column", "Type", "Non-Empty", "Empty", "SUM (Formula)", "AVERAGE (Formula)", "MIN (Formula)", "MAX (Formula)"]]
    summary_rows.append([
        "Total Data Rows",
        "dataset",
        len(rows),
        0,
        _Formula(f"COUNTA('{data_sheet_name}'!A2:A{max(last_row, 2)})", cached=len(rows), style=3),
        "",
        "",
        "",
    ])
    for col_idx, st in enumerate(stats, start=1):
        col_l = _col_letter(col_idx)
        rng = f"'{data_sheet_name}'!{col_l}2:{col_l}{max(last_row, 2)}"
        if st["type"] == "numeric" and rows:
            summary_rows.append([
                st["column"],
                "numeric",
                st["non_empty"],
                st["empty_count"],
                _Formula(f"SUM({rng})", cached=st["sum"], style=3),
                _Formula(f"AVERAGE({rng})", cached=st["average"], style=3),
                _Formula(f"MIN({rng})", cached=st["min"], style=3),
                _Formula(f"MAX({rng})", cached=st["max"], style=3),
            ])
        else:
            summary_rows.append([st["column"], st["type"], st["non_empty"], st["empty_count"], "-", "-", "-", "-"])

    out = Path(output_xlsx_path).expanduser()
    _write_xlsx(
        out,
        [
            {"name": "01_Executive_Summary", "rows": summary_rows, "col_widths": [26.0, 12.0, 12.0, 10.0, 16.0, 18.0, 16.0, 16.0]},
            {"name": data_sheet_name, "rows": data_rows, "col_widths": [max(14.0, min(38.0, len(h) + 6.0)) for h in headers]},
        ],
    )
    return {
        "ok": True,
        "output_xlsx": str(out),
        "bytes": out.stat().st_size,
        "row_count": len(rows),
        "numeric_columns": sum(1 for s in stats if s["type"] == "numeric"),
        "sheets": ["01_Executive_Summary", data_sheet_name],
        "macro_free": True,
    }


def csv_to_formula_xlsx(csv_path: str, output_xlsx_path: str, sheet_title: str = "Source_Data") -> dict[str, Any]:
    """Convert a CSV file into a styled, zero-macro Excel .xlsx workbook with formula summary sheet."""
    try:
        if Path(csv_path).suffix.lower() != ".csv":
            return {"ok": False, "error": "EXPECTED_CSV_EXTENSION"}
        return _build_formula_workbook(csv_path, output_xlsx_path, sheet_title)
    except Exception as exc:
        return {"ok": False, "error": str(exc)}


def json_to_formula_xlsx(json_path: str, output_xlsx_path: str, sheet_title: str = "Source_Data") -> dict[str, Any]:
    """Convert a JSON array of objects into a styled, zero-macro Excel .xlsx workbook with formula summary sheet."""
    try:
        if Path(json_path).suffix.lower() != ".json":
            return {"ok": False, "error": "EXPECTED_JSON_EXTENSION"}
        return _build_formula_workbook(json_path, output_xlsx_path, sheet_title)
    except Exception as exc:
        return {"ok": False, "error": str(exc)}


def generate_html_kpi_summary(input_path: str, output_html_path: str, title: str = "Executive KPI Summary") -> dict[str, Any]:
    """Generate a standalone, XSS-escaped HTML KPI report from a CSV or JSON file."""
    try:
        headers, rows = _load_records(input_path)
        stats = _profile(headers, rows)
        cards = [f'<div class="card"><div class="k">Total Rows</div><div class="v">{len(rows)}</div></div>']
        for st in [s for s in stats if s["type"] == "numeric"][:6]:
            cards.append(
                f'<div class="card"><div class="k">{html.escape(st["column"])} (SUM)</div>'
                f'<div class="v">{st["sum"]:,.2f}</div>'
                f'<div class="sub">Avg {st["average"]:,.2f} · Min {st["min"]:,.2f} · Max {st["max"]:,.2f}</div></div>'
            )
        th = "".join(f"<th>{html.escape(h)}</th>" for h in headers)
        tr_list = []
        for r in rows[:25]:
            tds = "".join(f"<td>{html.escape('' if r.get(h) is None else str(r.get(h)))}</td>" for h in headers)
            tr_list.append(f"<tr>{tds}</tr>")
        doc = f"""<!doctype html>
<html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>{html.escape(title)}</title>
<style>
body{{margin:0;padding:24px;font-family:system-ui,-apple-system,sans-serif;background:#0f172a;color:#e2e8f0}}
h1{{margin:0 0 16px;font-size:24px}}.grid{{display:grid;grid-template-columns:repeat(auto-fit,minmax(190px,1fr));gap:12px;margin-bottom:20px}}
.card{{background:#1e293b;border:1px solid #334155;border-radius:10px;padding:14px}}.k{{font-size:12px;color:#94a3b8}}.v{{font-size:22px;font-weight:700;margin-top:4px}}.sub{{font-size:11px;color:#64748b;margin-top:4px}}
table{{width:100%;border-collapse:collapse;font-size:13px;background:#1e293b}}th,td{{border:1px solid #334155;padding:8px;text-align:left}}th{{background:#0b1120;color:#7dd3fc}}
</style></head><body><h1>{html.escape(title)}</h1><div class="grid">{"".join(cards)}</div>
<table><thead><tr>{th}</tr></thead><tbody>{"".join(tr_list)}</tbody></table>
<p style="font-size:12px;color:#94a3b8;margin-top:14px">Generated offline by sheetforge-mcp (previewing first {min(len(rows), 25)} of {len(rows)} rows).</p></body></html>"""
        out = Path(output_html_path).expanduser()
        out.parent.mkdir(parents=True, exist_ok=True)
        out.write_text(doc, encoding="utf-8")
        return {"ok": True, "output_html": str(out), "bytes": out.stat().st_size, "rows_total": len(rows)}
    except Exception as exc:
        return {"ok": False, "error": str(exc)}


TOOLS_SCHEMA: list[dict[str, Any]] = [
    {
        "name": "inspect_tabular_schema",
        "description": "Inspect columns, inferred types, nulls, and numeric stats (sum/avg/min/max) for a CSV or JSON file.",
        "inputSchema": {"type": "object", "properties": {"file_path": {"type": "string"}}, "required": ["file_path"]},
    },
    {
        "name": "csv_to_formula_xlsx",
        "description": "Convert a CSV file into a styled, zero-macro Excel .xlsx workbook with a SUM/AVERAGE/MIN/MAX formula summary sheet.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "csv_path": {"type": "string"},
                "output_xlsx_path": {"type": "string"},
                "sheet_title": {"type": "string", "default": "Source_Data"},
            },
            "required": ["csv_path", "output_xlsx_path"],
        },
    },
    {
        "name": "json_to_formula_xlsx",
        "description": "Convert a JSON array of objects into a styled, zero-macro Excel .xlsx workbook with formula summary sheet.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "json_path": {"type": "string"},
                "output_xlsx_path": {"type": "string"},
                "sheet_title": {"type": "string", "default": "Source_Data"},
            },
            "required": ["json_path", "output_xlsx_path"],
        },
    },
    {
        "name": "generate_html_kpi_summary",
        "description": "Generate a standalone, escaped HTML KPI summary report from a CSV or JSON dataset.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "input_path": {"type": "string"},
                "output_html_path": {"type": "string"},
                "title": {"type": "string", "default": "Executive KPI Summary"},
            },
            "required": ["input_path", "output_html_path"],
        },
    },
]


def handle_tool_call(name: str, arguments: dict[str, Any] | None) -> dict[str, Any]:
    args = arguments or {}
    if name == "inspect_tabular_schema":
        return inspect_tabular_schema(str(args.get("file_path", "")))
    if name == "csv_to_formula_xlsx":
        return csv_to_formula_xlsx(str(args.get("csv_path", "")), str(args.get("output_xlsx_path", "")), str(args.get("sheet_title", "Source_Data")))
    if name == "json_to_formula_xlsx":
        return json_to_formula_xlsx(str(args.get("json_path", "")), str(args.get("output_xlsx_path", "")), str(args.get("sheet_title", "Source_Data")))
    if name == "generate_html_kpi_summary":
        return generate_html_kpi_summary(str(args.get("input_path", "")), str(args.get("output_html_path", "")), str(args.get("title", "Executive KPI Summary")))
    raise ValueError(f"Unknown tool: {name}")


def handle_jsonrpc_message(msg: dict[str, Any]) -> dict[str, Any] | None:
    method = msg.get("method")
    msg_id = msg.get("id")
    params = msg.get("params") or {}
    if method == "notifications/initialized" or msg_id is None:
        return None
    if method == "initialize":
        return {
            "jsonrpc": "2.0",
            "id": msg_id,
            "result": {
                "protocolVersion": params.get("protocolVersion") or PROTOCOL_VERSION,
                "capabilities": {"tools": {}},
                "serverInfo": {"name": SERVER_NAME, "version": SERVER_VERSION},
            },
        }
    if method == "ping":
        return {"jsonrpc": "2.0", "id": msg_id, "result": {}}
    if method == "tools/list":
        return {"jsonrpc": "2.0", "id": msg_id, "result": {"tools": TOOLS_SCHEMA}}
    if method == "tools/call":
        try:
            data = handle_tool_call(str(params.get("name") or ""), params.get("arguments") or {})
            return {
                "jsonrpc": "2.0",
                "id": msg_id,
                "result": {"content": [{"type": "text", "text": json.dumps(data, indent=2)}], "isError": data.get("ok") is False},
            }
        except Exception as exc:
            return {"jsonrpc": "2.0", "id": msg_id, "result": {"content": [{"type": "text", "text": f"Error: {exc}"}], "isError": True}}
    return {"jsonrpc": "2.0", "id": msg_id, "error": {"code": -32601, "message": f"Method not found: {method}"}}


def serve_stdio() -> None:
    for line in sys.stdin:
        raw = line.strip()
        if not raw:
            continue
        try:
            msg = json.loads(raw)
        except json.JSONDecodeError as exc:
            sys.stdout.write(json.dumps({"jsonrpc": "2.0", "id": None, "error": {"code": -32700, "message": f"Parse error: {exc}"}}) + "\n")
            sys.stdout.flush()
            continue
        resp = handle_jsonrpc_message(msg)
        if resp is not None:
            sys.stdout.write(json.dumps(resp) + "\n")
            sys.stdout.flush()


def main() -> None:
    parser = argparse.ArgumentParser(description="SheetForge MCP server & CSV/JSON to Excel (.xlsx) CLI")
    parser.add_argument("--inspect", help="Inspect schema and stats of a CSV or JSON file")
    parser.add_argument("--to-xlsx", nargs=2, metavar=("INPUT", "OUTPUT_XLSX"), help="Convert CSV/JSON to formula .xlsx")
    parser.add_argument("--to-html", nargs=2, metavar=("INPUT", "OUTPUT_HTML"), help="Generate HTML KPI report")
    parser.add_argument("--title", default="Executive KPI Summary")
    parser.add_argument("--sheet-title", default="Source_Data")
    parser.add_argument("--self-test", action="store_true")
    args = parser.parse_args()

    if args.self_test:
        import tempfile
        with tempfile.TemporaryDirectory() as td:
            c = Path(td) / "sample.csv"
            x = Path(td) / "out.xlsx"
            c.write_text("item,amount\nWidget,10.5\nGadget,20.5\n", encoding="utf-8")
            res = csv_to_formula_xlsx(str(c), str(x))
            print(json.dumps({"self_test_ok": res.get("ok", False), "result": res}, indent=2))
            sys.exit(0 if res.get("ok") else 1)
    if args.inspect:
        res = inspect_tabular_schema(args.inspect)
        print(json.dumps(res, indent=2))
        sys.exit(0 if res.get("ok") else 1)
    if args.to_xlsx:
        inp, outp = args.to_xlsx
        res = json_to_formula_xlsx(inp, outp, args.sheet_title) if inp.lower().endswith(".json") else csv_to_formula_xlsx(inp, outp, args.sheet_title)
        print(json.dumps(res, indent=2))
        sys.exit(0 if res.get("ok") else 1)
    if args.to_html:
        res = generate_html_kpi_summary(args.to_html[0], args.to_html[1], args.title)
        print(json.dumps(res, indent=2))
        sys.exit(0 if res.get("ok") else 1)

    serve_stdio()


if __name__ == "__main__":
    main()
