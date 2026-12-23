"""Deterministic offline unit & MCP JSON-RPC tests for sheetforge-mcp."""

from __future__ import annotations

import json
import tempfile
import unittest
import zipfile
from pathlib import Path

import sheetforge_mcp as sf


class TestSheetForgeMcp(unittest.TestCase):
    def test_mcp_handshake(self) -> None:
        init = sf.handle_jsonrpc_message({"jsonrpc": "2.0", "id": 1, "method": "initialize", "params": {"protocolVersion": "2024-11-05"}})
        assert init is not None
        self.assertEqual(init["result"]["serverInfo"]["name"], "sheetforge-mcp")
        tl = sf.handle_jsonrpc_message({"jsonrpc": "2.0", "id": 2, "method": "tools/list"})
        assert tl is not None
        self.assertEqual(len(tl["result"]["tools"]), 4)

    def test_csv_to_formula_xlsx(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            inp = Path(td) / "sales.csv"
            out = Path(td) / "sales.xlsx"
            inp.write_text("region,revenue,units\nNorth,120.5,4\nSouth,79.5,6\n", encoding="utf-8")
            res = sf.csv_to_formula_xlsx(str(inp), str(out), "Sales")
            self.assertTrue(res["ok"])
            self.assertEqual(res["numeric_columns"], 2)
            with zipfile.ZipFile(out) as zf:
                s1 = zf.read("xl/worksheets/sheet1.xml").decode("utf-8")
                self.assertIn("<f>SUM(", s1)
                self.assertIn("<f>AVERAGE(", s1)
                self.assertIn("MIN(", s1)
                self.assertIn("MAX(", s1)

    def test_json_to_formula_xlsx_and_schema(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            inp = Path(td) / "items.json"
            out = Path(td) / "items.xlsx"
            inp.write_text(json.dumps([
                {"sku": "A1", "price": 15.0, "meta": {"ok": True}},
                {"sku": "B2", "price": 25.0, "meta": {"ok": False}},
            ]), encoding="utf-8")
            prof = sf.inspect_tabular_schema(str(inp))
            self.assertTrue(prof["ok"])
            self.assertEqual(prof["row_count"], 2)
            res = sf.json_to_formula_xlsx(str(inp), str(out))
            self.assertTrue(res["ok"])
            self.assertTrue(out.exists())

    def test_html_kpi_escapes_xss(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            inp = Path(td) / "xss.csv"
            out = Path(td) / "report.html"
            inp.write_text("label,val\n<script>alert(1)</script>,42\n", encoding="utf-8")
            res = sf.generate_html_kpi_summary(str(inp), str(out), "Test <Title>")
            self.assertTrue(res["ok"])
            html_txt = out.read_text(encoding="utf-8")
            self.assertNotIn("<script>alert(1)</script>", html_txt)
            self.assertIn("&lt;script&gt;alert(1)&lt;/script&gt;", html_txt)


if __name__ == "__main__":
    unittest.main()
