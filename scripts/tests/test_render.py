import json
import sys
import tempfile
import unittest
from contextlib import redirect_stdout
from io import StringIO
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import render_plan as rp  # noqa: E402


class Render(unittest.TestCase):
    def go(self, md, *flags, summary=None):
        with tempfile.TemporaryDirectory() as t, redirect_stdout(StringIO()) as log:
            t = Path(t)
            (t / "p.md").write_text(md)
            (t / "s.json").write_text(json.dumps(summary or {"year1.revenue": "€10", "table.x": "| a | b |\n| --- | ---: |\n| c | €1 |", "chart.c": "<svg></svg>"}))
            code = rp.main([str(t / "p.md"), "--summary", str(t / "s.json"), "--out", str(t / "o"), *flags])
            f = t / "o/business-plan.html"
            return code, log.getvalue(), f.read_text() if f.exists() else ""

    def test_figures_tables_charts_and_sources(self):
        code, _, h = self.go("# Fin\nWe make {{year1.revenue}} [S1].\n\n{{table.x}}\n\n{{chart.c}}\n\n[S1]: Office, data. https://x.org/a_b?c=1&d=2")
        self.assertEqual(code, 0)
        for t in ("We make €10", '<td class="r">€1</td>', "<figure><svg>", '<p id="S1">', 'href="https://x.org/a_b?c=1&amp;d=2"'):
            self.assertIn(t, h)

    def test_text_columns_stay_left_and_assumption_sources_are_checked(self):
        s = {"table.assumptions": "| A | Source |\n| --- | ---: |\n| rent | agent |\n| tax | [S7] |\n| x | |"}
        code, log, _ = self.go("# A\n{{table.assumptions}}", summary=s)
        self.assertEqual(code, 1)
        self.assertIn("[S7] is cited", log)
        self.assertIn("<td>agent</td>", self.go("# A\n{{table.assumptions}}\n\n[S7]: Tax office. https://t.org", summary=s)[2])

    def test_errors_block_and_draft_marks(self):
        md = "# A\nTBD {{year9.revenue}} [S4]"
        code, log, h = self.go(md)
        self.assertEqual((code, h), (1, ""))
        for t in ("placeholder", "year1.revenue", "[S4] is cited"):
            self.assertIn(t, log)
        self.assertIn("Draft: 3", self.go(md, "--draft")[2])

    def test_html_is_escaped_and_bad_links_dropped(self):
        h = self.go("# A\n<script>x</script> [y](javascript:z)")[2]
        self.assertNotIn("<script>", h)
        self.assertNotIn("javascript:", h)

    def test_nested_lists_are_well_formed(self):
        h = self.go("- a\n  - b\n  - c\n- d\n\n1. e")[2]
        self.assertIn("<ul>\n<li>a\n<ul>\n<li>b\n</li>\n<li>c\n</li></ul>\n</li>\n<li>d\n</li></ul>\n<ol>", h)

    def test_unsourced_market_number_is_flagged(self):
        self.assertIn("without a source", self.go("# Market\nThe market is worth €4 billion.")[1])


if __name__ == "__main__":
    unittest.main()
