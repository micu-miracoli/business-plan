"""python3 -m unittest discover scripts/tests   (the workbook test also needs: pip install formulas openpyxl)"""
import copy
import json
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / "scripts"))
import model  # noqa: E402

EXAMPLE = json.loads((ROOT / "assets/assumptions.example.json").read_text())


def tiny(**kw):
    d = {"start": "2027-01", "months": 24, "opening_cash": 1000,
         "revenue_streams": [{"name": "X", "price": 10, "mature_units": 100, "months_to_mature": 1, "variable_cost_per_unit": 4}],
         "fixed_costs": [{"name": "Rent", "monthly": 200}]}
    d.update(kw)
    return d


def stress_input():
    """Uses every feature at once: existing loan, grace, grant, drawings, tax, caps, delays, long credit terms."""
    d = copy.deepcopy(EXAMPLE)
    d["opening_cash"] = 9000
    d["working_capital"] = {"receivable_days": 47, "payable_days": 65, "inventory_days": 20}
    d["revenue_streams"][0]["capacity_per_month"] = 3500
    d["revenue_streams"][0]["price_increase_annual"] = .02
    d["revenue_streams"][1].update(starting_customers=30, cost_increase_annual=.04)
    d["fixed_costs"][4]["end_month"] = 20
    d["owner_drawings"] = [{"name": "Draw", "monthly": 500, "start_month": 4}]
    d["funding"] += [{"name": "Old loan", "type": "loan", "amount": 8000, "month": 0, "annual_rate": 0, "term_months": 20},
                     {"name": "Grant", "type": "grant", "amount": 5000, "month": 7}]
    return d


class Engine(unittest.TestCase):
    def test_hand_calculation(self):
        L = model.run(model.normalise(tiny()))
        self.assertAlmostEqual(L["ebitda"][0], 100 * 6 - 200)
        self.assertAlmostEqual(L["cash"][-1], 1000 + 24 * 400)

    def test_loan_is_repaid_and_payment_matches_annuity(self):
        a = model.normalise(tiny(funding=[{"name": "L", "type": "loan", "amount": 10000, "month": 1, "annual_rate": .06, "term_months": 18, "grace_months": 6}]))
        L = model.run(a)
        self.assertAlmostEqual(L["debt"][18], 0, places=6)
        self.assertAlmostEqual(L["interest"][8] + L["principal"][8], 860.66, places=2)
        self.assertEqual(L["principal"][6], 0)

    def test_receivables_delay_cash(self):
        L = model.run(model.normalise(tiny(working_capital={"receivable_days": 45})))
        self.assertAlmostEqual(L["receivables"][5], 1500)

    def test_tax_uses_losses_and_is_paid_later(self):
        d = tiny(startup_costs=[{"name": "s", "amount": 4800, "month": 1}], tax={"profit_tax_rate": .25, "payment_month": 6}, months=36)
        L = model.run(model.normalise(d))
        self.assertAlmostEqual(sum(L["tax"][:12]), 0)
        self.assertAlmostEqual(sum(L["tax"][12:24]), 1200)
        self.assertAlmostEqual(L["taxpaid"][29], 1200)

    def test_churn(self):
        s = {"name": "S", "model": "subscription", "price": 10, "mature_units": 10, "months_to_mature": 1, "monthly_churn": .1}
        L = model.run(model.normalise(tiny(revenue_streams=[s])))
        self.assertAlmostEqual(L["s0units"][1], 19)

    def test_balances_in_every_scenario(self):
        a = model.normalise(stress_input())
        for sc in [{}] + [s for _, s in model.STRESSES] + list(a["scenarios"].values()):
            self.assertLess(max(abs(x) for x in model.run(a, sc)["balance"]), 1e-6)

    def test_typo_and_percent_mistakes_are_rejected(self):
        d = tiny()
        d["revenue_streams"][0]["montly_churn"] = .1
        d["staff"] = [{"name": "A", "annual_salary": 1, "on_cost_pct": 32}]
        with self.assertRaises(model.InputError) as e:
            model.normalise(d)
        self.assertIn("montly_churn", str(e.exception))
        self.assertIn("fractions", str(e.exception))

    def test_warnings(self):
        text = " ".join(w for _, w in model.analyse(model.normalise(tiny(opening_cash=0, startup_costs=[{"name": "a", "amount": 5000}])))["warnings"])
        for t in ("Cash runs out", "Nobody is paid", "insurance", "EBITDA margin"):
            self.assertIn(t, text)

    def test_drawings_count_in_break_even(self):
        R = model.analyse(model.normalise(tiny(owner_drawings=[{"name": "Living", "monthly": 300}])))
        self.assertAlmostEqual(R["breakeven"], 500 / .6)

    def test_low_point_ignores_months_before_funding(self):
        R = model.analyse(model.normalise(tiny(funding=[{"name": "E", "type": "equity", "amount": 9000, "month": 3}])))
        self.assertEqual(model.lowest(R["L"])[1], 3)

    def test_ranking_sees_price_when_the_low_point_is_before_sales(self):
        d = tiny(funding=[{"name": "E", "type": "equity", "amount": 500, "month": 1}, {"name": "F", "type": "equity", "amount": 9000, "month": 5}])
        d["revenue_streams"][0]["start_month"] = 5
        self.assertEqual(model.analyse(model.normalise(d))["rank"][0][1]["key"], "price")

    def test_volume_floor(self):
        R = model.analyse(model.normalise(tiny()))
        self.assertGreaterEqual(min(model.run(model.normalise(tiny()), {"volume": R["volume_floor"]})["cash"]), 0)


class Workbook(unittest.TestCase):
    def check(self, d, live):
        try:
            import formulas
            import openpyxl
        except ImportError:
            self.skipTest("formulas/openpyxl not installed")
        a = model.normalise(d)
        with tempfile.TemporaryDirectory() as t:
            p = Path(t) / "m.xlsx"
            model.workbook(a, model.analyse(a), p)
            wb = openpyxl.load_workbook(p)
            for r in range(1, 14):   # flip the live scenario cells, then recalculate from the formulas alone
                k = str(wb["Assumptions"].cell(r, 2).value).replace(" ", "_")
                if k in live:
                    wb["Assumptions"].cell(r, 3).value = live[k]
            wb.save(p)
            sol = formulas.ExcelModel().loads(str(p)).finish().calculate()
            get = {k.split("]")[1].replace("'", ""): v for k, v in sol.items() if "]" in k and ":" not in k}
            L, seen = model.run(a, live), 0
            names = {"Revenue": "revenue", "Operating profit (EBITDA)": "ebitda", "Net profit": "profit", "Closing cash": "cash", "Payables": "payables",
                     "Loans outstanding": "debt", "Tax paid": "taxpaid", "Owners' equity": "equitybal", "Check (must be 0)": None}
            for r in range(5, wb["Monthly"].max_row + 1):
                n = wb["Monthly"].cell(r, 1).value
                if n in names:
                    for m in range(1, a["months"] + 1):
                        v = float(get[f"MONTHLY!{model.xlsx.col(m + 2)}{r}"].value[0, 0])
                        self.assertAlmostEqual(v, L[names[n]][m - 1] if names[n] else 0, places=2, msg=f"{n} month {m}")
                    seen += 1
            self.assertEqual(seen, len(names))

    def test_formulas_match_engine(self):
        self.check(stress_input(), {})

    def test_formulas_match_engine_when_scenario_cells_change(self):
        self.check(stress_input(), {"volume": .8, "price": .95, "variable_costs": 1.1, "fixed_costs": 1.05, "startup_costs": 1.2, "delay_months": 2, "extra_receivable_days": 30})


if __name__ == "__main__":
    unittest.main()
