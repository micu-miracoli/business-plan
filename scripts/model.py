#!/usr/bin/env python3
"""Driver-based financial model for a business plan. Standard library only.

  model.py check assumptions.json              validate, then print results and warnings
  model.py build assumptions.json --out DIR    also write financial-model.xlsx (live formulas),
                                               summary.json (figures for render_plan.py) and financials.md

The input format is documented in references/financials.md; assets/assumptions.example.json is a full example.
"""
import argparse
import copy
import json
import math
import re
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import xlsx  # noqa: E402

BASE = {"volume": 1.0, "price": 1.0, "variable_costs": 1.0, "fixed_costs": 1.0, "startup_costs": 1.0,
        "delay_months": 0, "extra_receivable_days": 0}
DEFAULT_SCENARIOS = {
    "Downside": {"volume": 0.75, "variable_costs": 1.05, "fixed_costs": 1.05, "startup_costs": 1.15, "delay_months": 3},
    "Upside": {"volume": 1.15}}
STRESSES = [("Sales volume 20% lower", {"volume": .8}), ("Prices 10% lower", {"price": .9}),
            ("Variable costs 10% higher", {"variable_costs": 1.1}), ("Staff and overheads 10% higher", {"fixed_costs": 1.1}),
            ("Start-up costs 20% higher", {"startup_costs": 1.2}), ("Opening 3 months late", {"delay_months": 3}),
            ("Customers pay 30 days later", {"extra_receivable_days": 30})]
BASES = ("quoted", "sourced", "estimate", "guess")
REQ = object()
RAMP = {"start_month": 1, "start_units": 0, "mature_units": REQ, "months_to_mature": 12, "annual_growth_after": 0}
STREAM = {"price": REQ, "sales_tax_included": 0, "price_increase_annual": 0, "variable_cost_per_unit": 0,
          "variable_cost_pct": 0, "cost_increase_annual": 0, "capacity_per_month": None, "starting_customers": 0,
          "monthly_churn": 0, "cac": 0, "serviceable_customers": None, **RAMP}
TABLES = {
    "fixed_costs": {"monthly": REQ, "start_month": 1, "end_month": None, "annual_increase": 0},
    "staff": {"annual_salary": REQ, "headcount": 1, "on_cost_pct": REQ, "start_month": 1, "end_month": None, "annual_increase": 0},
    "startup_costs": {"amount": REQ, "month": 1, "life_years": 0},
    "funding": {"amount": REQ, "month": 1, "annual_rate": 0, "term_months": 0, "grace_months": 0},
    "owner_drawings": {"monthly": REQ, "start_month": 1, "end_month": None, "annual_increase": 0}}
TEXT = {"name", "source", "basis", "notes"}
TOP = {"business", "currency", "start", "months", "opening_cash", "revenue_streams", "working_capital", "tax", "scenarios",
       "dscr_target", "minimum_cash", "notes", *TABLES}
PLAN_CHOICES = {"start_month", "end_month", "month", "life_years", "grace_months", "payment_month", "dscr_target", "minimum_cash", "opening_cash"}
LABELS = {"on_cost_pct": "employer on-costs", "variable_cost_pct": "variable cost, % of price", "cac": "cost to acquire a customer",
          "sales_tax_included": "sales tax in the price", "monthly_churn": "customers lost per month"}
INTS = {"start_month", "end_month", "months_to_mature", "month", "term_months", "grace_months", "payment_month"}


class InputError(Exception):
    pass


def number(x, where):
    if isinstance(x, bool) or not isinstance(x, (int, float)) or not math.isfinite(x):
        raise InputError(f"{where}: expected a number, got {x!r}")
    return x


def normalise(raw):
    """Fill defaults, reject typos and impossible values, and collect an evidence ledger."""
    errs, ledger = [], []
    unknown = set(raw) - TOP
    if unknown:
        errs.append(f"unknown top-level keys: {', '.join(sorted(unknown))}")

    def take(obj, spec, where, extra=(), owner=None):
        if not isinstance(obj, dict):
            errs.append(f"{where}: expected an object")
            return {}
        bad = set(obj) - set(spec) - TEXT - set(extra)
        if bad:
            errs.append(f"{where}: unknown keys {', '.join(sorted(bad))} (allowed: {', '.join(sorted(spec))})")
        out = {k: obj[k] for k in obj if k in TEXT or k in extra}
        for k, default in spec.items():
            v, src, basis = obj.get(k), obj.get("source", ""), obj.get("basis")
            if isinstance(v, dict):
                src, basis = v.get("source", src), v.get("basis", basis)
                if set(v) - {"value", "source", "basis", "notes"}:
                    errs.append(f"{where}.{k}: use only value, source, basis, notes")
                v = v.get("value")
            if v is None:
                if default is REQ:
                    errs.append(f"{where}.{k}: required")
                out[k] = None if default is REQ else default
                continue
            try:
                number(v, f"{where}.{k}")
            except InputError as e:
                errs.append(str(e))
                continue
            if k in INTS and v != int(v):
                errs.append(f"{where}.{k}: must be a whole number")
                continue
            if v < 0 and k not in ("annual_growth_after", "price_increase_annual", "annual_increase", "cost_increase_annual"):
                errs.append(f"{where}.{k}: cannot be negative")
            if (k.endswith("_pct") or k in ("monthly_churn", "annual_rate", "sales_tax_included", "profit_tax_rate")) and v > 1:
                errs.append(f"{where}.{k}: write percentages as fractions (0.05 for 5%), got {v}")
            if basis is not None and basis not in BASES:
                errs.append(f"{where}.{k}: basis must be one of {', '.join(BASES)}")
            out[k] = int(v) if k in INTS else v
            if k in PLAN_CHOICES or (owner and owner[0] == "funding" and k == "amount"):
                continue  # decisions, not facts that need evidence
            ledger.append({"path": owner + (k,) if owner else (k,), "label": f"{obj.get('name', where.replace('_', ' ').capitalize())}: {LABELS.get(k, k.replace('_', ' '))}",
                           "value": v, "key": k, "source": src, "basis": basis or "unstated"})
        return out

    a = {"business": raw.get("business", "Business"), "currency": raw.get("currency", "EUR"),
         "scenarios": raw.get("scenarios", DEFAULT_SCENARIOS)}
    m = re.fullmatch(r"(\d{4})-(\d{2})", str(raw.get("start", "")))
    if not m or not 1 <= int(m[2]) <= 12:
        errs.append('start: required, as "YYYY-MM"')
        a["start"] = (2000, 1)
    else:
        a["start"] = (int(m[1]), int(m[2]))
    a["months"] = raw.get("months", 36)
    if a["months"] not in (12, 24, 36, 48, 60):
        errs.append("months: use 12, 24, 36, 48 or 60")
        a["months"] = 36
    a.update(take({k: raw[k] for k in ("opening_cash", "dscr_target", "minimum_cash") if k in raw},
                  {"opening_cash": 0, "dscr_target": 1.25, "minimum_cash": 0}, "opening"))
    a["working_capital"] = take(raw.get("working_capital", {}), {"receivable_days": 0, "payable_days": 0, "inventory_days": 0},
                                "working_capital", owner=("working_capital",))
    a["tax"] = take(raw.get("tax", {}), {"profit_tax_rate": 0, "payment_month": 6}, "tax", owner=("tax",))
    for k in ("receivable_days", "payable_days", "inventory_days"):
        if (a["working_capital"].get(k) or 0) > 150:
            errs.append(f"working_capital.{k}: at most 150")
    if not 1 <= (a["tax"].get("payment_month") or 1) <= 12:
        errs.append("tax.payment_month: 1 to 12 (months after the year end)")

    a["revenue_streams"] = []
    if not raw.get("revenue_streams"):
        errs.append("revenue_streams: at least one is required")
    for i, s in enumerate(raw.get("revenue_streams", [])):
        w = f"revenue_streams[{i}]"
        o = take(s, STREAM, w, ("model", "seasonality", "unit"), ("revenue_streams", i))
        o.setdefault("name", f"Stream {i+1}")
        o["model"] = s.get("model", "units")
        if o["model"] not in ("units", "subscription"):
            errs.append(f"{w}.model: units or subscription")
        if o["model"] == "units" and any(s.get(k) for k in ("monthly_churn", "cac", "starting_customers")):
            errs.append(f"{w}: monthly_churn, cac and starting_customers need model: subscription "
                        "(for units, put acquisition cost in variable_cost_per_unit)")
        if o["model"] == "subscription" and s.get("capacity_per_month"):
            errs.append(f"{w}: capacity_per_month only applies to model: units")
        sea = s.get("seasonality") or [1] * 12
        if len(sea) != 12 or any(isinstance(x, bool) or not isinstance(x, (int, float)) or x < 0 for x in sea) or not sum(sea):
            errs.append(f"{w}.seasonality: 12 non-negative factors, January first")
            sea = [1] * 12
        avg = sum(sea) / 12
        o["seasonality"] = [x / avg for x in sea]
        a["revenue_streams"].append(o)
    for t, spec in TABLES.items():
        a[t] = []
        for i, row in enumerate(raw.get(t, [])):
            w = f"{t}[{i}]"
            o = take(row, spec, w, ("type",) if t == "funding" else (), (t, i))
            o.setdefault("name", f"{t} {i+1}")
            if t == "funding":
                o["type"] = row.get("type")
                if o["type"] not in ("equity", "loan", "grant"):
                    errs.append(f"{w}.type: equity, loan or grant")
                if o["type"] == "loan" and (o.get("term_months") or 0) <= (o.get("grace_months") or 0):
                    errs.append(f"{w}: term_months must exceed grace_months")
                if o["type"] != "loan" and o.get("month") == 0:
                    errs.append(f"{w}: month 0 is for existing loans only; put cash already held in opening_cash")
            a[t].append(o)
    for t in ("fixed_costs", "staff", "startup_costs", "owner_drawings", "revenue_streams"):
        for i, o in enumerate(a[t]):
            if o.get("start_month", o.get("month", 1)) == 0:
                errs.append(f"{t}[{i}]: months count from 1")
    for t in ("startup_costs", "funding"):
        for i, o in enumerate(a[t]):
            if (o.get("month") or 0) > a["months"]:
                errs.append(f"{t}[{i}].month is after the end of the forecast")
    if not isinstance(a["scenarios"], dict):
        errs.append("scenarios: expected an object")
        a["scenarios"] = {}
    for n, sc in a["scenarios"].items():
        if not isinstance(sc, dict) or set(sc) - set(BASE):
            errs.append(f"scenarios.{n}: use only {', '.join(BASE)}")
            continue
        for k, v in sc.items():
            if isinstance(v, bool) or not isinstance(v, (int, float)) or v < 0:
                errs.append(f"scenarios.{n}.{k}: a non-negative number")
        if not isinstance(sc.get("delay_months", 0), int) or sc.get("extra_receivable_days", 0) > 30:
            errs.append(f"scenarios.{n}: delay_months must be whole; extra_receivable_days at most 30")
    if errs:
        raise InputError("\n".join("- " + e for e in errs))
    a["ledger"] = ledger
    return a


def pmt(rate, n, amount):
    r = rate / 12
    return amount / n if r == 0 else amount * r / (1 - (1 + r) ** -n)


def weights(days):
    return [max(0.0, min(1.0, days / 30 - i)) for i in range(6)]


def run(a, scenario=None):
    """Return {line: [monthly values]}. Must mirror the formulas in workbook(); the tests compare the two."""
    s = {**BASE, **(scenario or {})}
    N, M = a["months"], range(1, a["months"] + 1)
    yr = lambda m: (m - 1) // 12
    L = {}

    def add(k, f):
        L[k] = vals = []
        for m in M:
            vals.append(float(f(m)))

    def prev(k, m):
        return L[k][m - 2] if m > 1 else 0.0

    def total(keys):
        return lambda m: sum(L[k][m - 1] for k in keys)

    rev, var, acq = [], [], []
    for i, r in enumerate(a["revenue_streams"]):
        def ramp(m, r=r):
            age, rm = m - r["start_month"] - s["delay_months"] + 1, r["months_to_mature"]
            if age < 1:
                return 0
            base = r["mature_units"] if rm <= 1 else r["start_units"] + (r["mature_units"] - r["start_units"]) * min(1, (age - 1) / (rm - 1))
            v = base * (1 + r["annual_growth_after"]) ** (max(0, age - rm) / 12)
            return v * r["seasonality"][(a["start"][1] - 1 + m - 1) % 12] * s["volume"]
        k = f"s{i}"
        if r["model"] == "subscription":
            add(k + "new", ramp)
            L[k + "units"] = u = []
            for m in M:
                u.append((u[-1] if u else r["starting_customers"]) * (1 - r["monthly_churn"]) + L[k + "new"][m - 1])
            add(k + "acq", lambda m: L[k + "new"][m - 1] * r["cac"] * s["variable_costs"])
            acq.append(k + "acq")
        else:
            cap = r["capacity_per_month"]
            add(k + "units", lambda m: min(ramp(m), cap) if cap is not None else ramp(m))
        add(k + "rev", lambda m: L[k + "units"][m - 1] * r["price"] / (1 + r["sales_tax_included"])
            * (1 + r["price_increase_annual"]) ** yr(m) * s["price"])
        add(k + "var", lambda m: (L[k + "units"][m - 1] * r["variable_cost_per_unit"] * (1 + r["cost_increase_annual"]) ** yr(m)
                                  + L[k + "rev"][m - 1] * r["variable_cost_pct"]) * s["variable_costs"])
        rev.append(k + "rev")
        var.append(k + "var")
    add("revenue", total(rev))
    add("variable", total(var))
    add("gross", lambda m: L["revenue"][m - 1] - L["variable"][m - 1])
    add("acquisition", total(acq))

    def recurring(o, monthly, mult):
        return lambda m: (monthly * (1 + o["annual_increase"]) ** yr(m) * mult
                          if o["start_month"] <= m <= (o["end_month"] or N) else 0)
    for i, o in enumerate(a["staff"]):
        add(f"p{i}", recurring(o, o["annual_salary"] / 12 * o["headcount"] * (1 + o["on_cost_pct"]), s["fixed_costs"]))
    add("staff", total([f"p{i}" for i in range(len(a["staff"]))]))
    for i, o in enumerate(a["fixed_costs"]):
        add(f"f{i}", recurring(o, o["monthly"], s["fixed_costs"]))
    add("fixed", total([f"f{i}" for i in range(len(a["fixed_costs"]))]))
    capex = [o for o in a["startup_costs"] if o["life_years"]]
    oneoff = [o for o in a["startup_costs"] if not o["life_years"]]
    add("oneoff", lambda m: sum(o["amount"] for o in oneoff if o["month"] == m) * s["startup_costs"])
    add("ebitda", lambda m: L["gross"][m - 1] - sum(L[k][m - 1] for k in ("acquisition", "staff", "fixed", "oneoff")))
    add("grants", lambda m: sum(o["amount"] for o in a["funding"] if o["type"] == "grant" and o["month"] == m))
    add("capex", lambda m: sum(o["amount"] for o in capex if o["month"] == m) * s["startup_costs"])
    add("depreciation", lambda m: sum(o["amount"] / (o["life_years"] * 12) for o in capex
                                      if o["month"] <= m < o["month"] + o["life_years"] * 12) * s["startup_costs"])
    loans = [o for o in a["funding"] if o["type"] == "loan"]
    for i, o in enumerate(loans):
        D, I, P, C = (f"l{i}{x}" for x in ("draw", "int", "prin", "bal"))
        for k in (D, I, P, C):
            L[k] = []
        opening = o["amount"] if o["month"] == 0 else 0.0
        pay = pmt(o["annual_rate"], o["term_months"] - o["grace_months"], o["amount"])
        for m in M:
            before = L[C][-1] if L[C] else opening
            interest = before * o["annual_rate"] / 12
            k = m - o["month"]
            principal = min(before, pay - interest) if o["grace_months"] < k <= o["term_months"] else 0.0
            draw = o["amount"] if m == o["month"] else 0.0
            L[D].append(draw), L[I].append(interest), L[P].append(principal), L[C].append(before + draw - principal)
    for name, x in (("draws", "draw"), ("interest", "int"), ("principal", "prin"), ("debt", "bal")):
        add(name, total([f"l{i}{x}" for i in range(len(loans))]))
    add("pbt", lambda m: L["ebitda"][m - 1] + L["grants"][m - 1] - L["depreciation"][m - 1] - L["interest"][m - 1])
    L["cumpbt"], L["taxcum"], L["taxpaidcum"] = [], [], []
    for m in M:
        L["cumpbt"].append(prev("cumpbt", m) + L["pbt"][m - 1])
        L["taxcum"].append(a["tax"]["profit_tax_rate"] * max(0, L["cumpbt"][-1]))
    add("tax", lambda m: L["taxcum"][m - 1] - prev("taxcum", m))
    L["taxpaid"] = []
    for m in M:
        pm, paid = a["tax"]["payment_month"], prev("taxpaidcum", m)
        due = max(0, L["taxcum"][m - pm - 1] - paid) if m > 12 and (m - pm) % 12 == 0 else 0
        L["taxpaid"].append(due)
        L["taxpaidcum"].append(paid + due)
    add("profit", lambda m: L["pbt"][m - 1] - L["tax"][m - 1])
    wc = a["working_capital"]
    lag = lambda ws, f: lambda m: sum(w * f(m - i) for i, w in enumerate(ws) if m - i >= 1)
    add("receivables", lag(weights(wc["receivable_days"] + s["extra_receivable_days"]), lambda m: L["revenue"][m - 1]))
    add("inventory", lambda m: L["variable"][min(m, N - 1)] * wc["inventory_days"] / 30)
    add("payables", lag(weights(wc["payable_days"]), lambda m: L["variable"][m - 1] + L["fixed"][m - 1]))
    add("wcmove", lambda m: -(L["receivables"][m - 1] - prev("receivables", m)) - (L["inventory"][m - 1] - prev("inventory", m))
        + (L["payables"][m - 1] - prev("payables", m)))
    add("equity", lambda m: sum(o["amount"] for o in a["funding"] if o["type"] == "equity" and o["month"] == m))
    for i, o in enumerate(a["owner_drawings"]):
        add(f"d{i}", recurring(o, o["monthly"], 1))
    add("drawings", total([f"d{i}" for i in range(len(a["owner_drawings"]))]))
    add("netcash", lambda m: L["ebitda"][m - 1] + L["grants"][m - 1] + L["wcmove"][m - 1] - L["taxpaid"][m - 1] - L["capex"][m - 1]
        + L["equity"][m - 1] + L["draws"][m - 1] - L["interest"][m - 1] - L["principal"][m - 1] - L["drawings"][m - 1])
    L["cash"] = []
    for m in M:
        L["cash"].append((L["cash"][-1] if L["cash"] else a["opening_cash"]) + L["netcash"][m - 1])
    L["nfa"] = []
    for m in M:
        L["nfa"].append(prev("nfa", m) + L["capex"][m - 1] - L["depreciation"][m - 1])
    eq = a["opening_cash"] - sum(o["amount"] for o in loans if o["month"] == 0)
    L["equitybal"] = []
    for m in M:
        L["equitybal"].append((L["equitybal"][-1] if L["equitybal"] else eq) + L["equity"][m - 1] + L["profit"][m - 1] - L["drawings"][m - 1])
    add("balance", lambda m: L["cash"][m - 1] + L["receivables"][m - 1] + L["inventory"][m - 1] + L["nfa"][m - 1] - L["payables"][m - 1]
        - (L["taxcum"][m - 1] - L["taxpaidcum"][m - 1]) - L["debt"][m - 1] - L["equitybal"][m - 1])
    return L


def years(a, L, key):
    return [sum(L[key][y * 12:y * 12 + 12]) for y in range(a["months"] // 12)]


def dscr(a, L):
    out = []
    for e, i, p in zip(years(a, L, "ebitda"), years(a, L, "interest"), years(a, L, "principal")):
        out.append(e / (i + p) if i + p > 0.005 else None)
    return out


def label(a, m):
    y, c = a["start"]
    t = y * 12 + c - 1 + m - 1
    return f"{'Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec'.split()[t % 12]} {t // 12}"


SYM = {"EUR": "€", "USD": "$", "GBP": "£"}


def money(a, v):
    v = 0 if abs(v) < .5 else v
    s = f"{abs(v):,.0f}"
    s = SYM[a["currency"]] + s if a["currency"] in SYM else f"{a['currency']} {s}"
    return "-" + s if v < 0 else s


def lowest(L):
    """Lowest closing cash and its month. Months before the first new funding count only if cash is negative."""
    v = min(L["cash"])
    if v >= 0:
        first = next((i for i, x in enumerate(zip(L["equity"], L["draws"], L["grants"])) if any(x)), 0)
        v = min(L["cash"][first:])
        return v, L["cash"].index(v, first) + 1
    return v, L["cash"].index(v) + 1


def unfunded(a):
    b = copy.deepcopy(a)
    b["funding"] = [o for o in b["funding"] if o["type"] == "loan" and o["month"] == 0]
    return b


def analyse(a):
    L = run(a)
    nY = a["months"] // 12
    R = {"L": L, "scenarios": [("Base", {}, L)] + [(n, s, run(a, s)) for n, s in a["scenarios"].items()]}
    R["stresses"] = [("Base case", L)] + [(n, run(a, s)) for n, s in STRESSES]
    # Funding need: the deepest cash trough if no new money came in.
    R["need"] = max(0, -lowest(run(unfunded(a)))[0])
    R["need_downside"] = max([R["need"]] + [max(0, -lowest(run(unfunded(a), s))[0]) for _, s, _ in R["scenarios"]])
    R["raised"] = sum(o["amount"] for o in a["funding"] if o["month"] > 0)
    # Reverse stress test: the volume at which cash just touches zero.
    if min(L["cash"]) < 0:
        R["volume_floor"] = None
    else:
        lo, hi = 0.0, 1.0
        if min(run(a, {"volume": 0})["cash"]) >= 0:
            hi = 0.0
        for _ in range(30):
            mid = (lo + hi) / 2
            lo, hi = (lo, mid) if min(run(a, {"volume": mid})["cash"]) >= 0 else (mid, hi)
        R["volume_floor"] = hi
    # Rank inputs by how much a 20% error hurts final cash. The low point alone misses inputs that act after a funding round.
    rank = []
    skip = {"term_months", "serviceable_customers", "sales_tax_included"}
    base_low = lowest(L)[0]
    for e in a["ledger"]:
        if e["key"] in skip or not e["value"]:
            continue
        worst, low = 0, 0
        for f in (.8, 1.2):
            b = copy.deepcopy(a)
            t = b
            for p in e["path"][:-1]:
                t = t[p]
            t[e["path"][-1]] = int(round(e["value"] * f)) if e["key"] in INTS else e["value"] * f
            if e["key"] in ("receivable_days", "payable_days"):
                t[e["path"][-1]] = min(180, t[e["path"][-1]])
            S = run(b)
            worst, low = min(worst, S["cash"][-1] - L["cash"][-1]), min(low, lowest(S)[0] - base_low)
        rank.append((worst, {**e, "low": low}))
    R["rank"] = sorted(rank, key=lambda x: x[0])
    R["dscr"] = dscr(a, L)
    e = [x - d for x, d in zip(L["ebitda"], L["drawings"])]   # an owner living off drawings needs them covered
    R["first_positive"] = next((i + 1 for i in range(len(e)) if L["revenue"][i] > 0 and sum(e[i:i + 3]) > 0 and e[i] > 0), None)
    y = nY - 1
    rv, vc = years(a, L, "revenue")[y], years(a, L, "variable")[y] + years(a, L, "acquisition")[y]
    fx = years(a, L, "staff")[y] + years(a, L, "fixed")[y] + years(a, L, "drawings")[y]
    R["cm"] = (rv - vc) / rv if rv else 0
    R["breakeven"] = fx / R["cm"] / 12 if R["cm"] > 0 else None
    R["units"] = []
    for i, r in enumerate(a["revenue_streams"]):
        p = r["price"] / (1 + r["sales_tax_included"])
        c = p * (1 - r["variable_cost_pct"]) - r["variable_cost_per_unit"]
        u = {"name": r["name"], "price": p, "contribution": c, "margin": c / p if p else 0}
        if r["model"] == "subscription" and r["monthly_churn"]:
            u["ltv"] = c / r["monthly_churn"]
            if r["cac"]:
                u["ltv_cac"], u["payback"] = u["ltv"] / r["cac"], (r["cac"] / c if c > 0 else None)
        R["units"].append(u)
    R["warnings"] = warnings(a, R)
    return R


def warnings(a, R):
    """Heuristics that catch what lenders and investors look for. They are prompts to think, not rules."""
    L, W, c = R["L"], [], lambda v: money(a, v)
    low, m = lowest(L)
    if low < 0:
        W.append(("HIGH", f"Cash runs out: the low point is {c(low)} in month {m} ({label(a, m)}). Raise more, spend less or start smaller."))
    elif low < a["minimum_cash"]:
        W.append(("HIGH", f"Cash falls to {c(low)} in month {m}, under the {c(a['minimum_cash'])} minimum you set."))
    else:
        i = m - 1
        out = L["staff"][i] + L["fixed"][i] + L["drawings"][i]
        if out and low < 2 * out:
            W.append(("MED", f"Thin buffer: the low point of {c(low)} covers {low / out:.1f} months of staff, overheads and drawings."))
    for n, _, S in R["scenarios"][1:]:
        if min(S["cash"]) < 0 <= low:
            v, k = lowest(S)
            W.append(("HIGH", f"'{n}' runs out of cash in month {next(i + 1 for i, x in enumerate(S['cash']) if x < 0)} (low point {c(v)}, month {k}). Say in the plan what you would do."))
    for y, d in enumerate(R["dscr"]):
        if d is not None and d < a["dscr_target"]:
            W.append(("HIGH" if y else "MED", f"Year {y+1} debt cover is {d:.2f}x, under the {a['dscr_target']:.2f}x target."))
    if R["first_positive"] is None:
        W.append(("HIGH", "The business never reaches a sustained operating profit in the forecast."))
    if R["cm"] <= 0:
        W.append(("HIGH", "Each sale loses money after variable costs, so growth makes it worse."))
    em, rv = years(a, L, "ebitda")[-1] - years(a, L, "drawings")[-1], years(a, L, "revenue")[-1]
    if rv and em / rv > .25:
        W.append(("MED", f"The final year's EBITDA margin is {em / rv:.0%}{' after drawings' if a['owner_drawings'] else ''}. Few small businesses reach that: compare it with the sector and look for missing staff or costs."))
    rs = years(a, L, "revenue")
    for y in range(1, len(rs)):
        if y > 1 and rs[y - 1] and rs[y] / rs[y - 1] > 2:
            W.append(("MED", f"Revenue grows {rs[y] / rs[y-1]:.1f}x in year {y+1}. Name what causes it and what it costs."))
    for i, (r, u) in enumerate(zip(a["revenue_streams"], R["units"])):
        if r["model"] == "units" and r["capacity_per_month"] is not None:
            peak = max(L[f"s{i}units"])
            if peak >= r["capacity_per_month"] * .9:
                W.append(("MED", f"{r['name']}: sales reach {peak / r['capacity_per_month']:.0%} of capacity (the model caps them there). Few businesses sustain that."))
        if r["serviceable_customers"]:
            share = max(L[f"s{i}units"]) / r["serviceable_customers"]
            if share > .1:
                W.append(("MED", f"{r['name']}: peaks at {share:.0%} of the serviceable customers you entered. Justify it."))
        if r["model"] == "units" and r["capacity_per_month"] is None:
            W.append(("LOW", f"{r['name']}: no capacity_per_month, so nothing stops sales exceeding what you can deliver."))
        if r["months_to_mature"] <= 2 and not r["starting_customers"]:
            W.append(("MED", f"{r['name']}: reaches full sales in {r['months_to_mature']} month(s). New businesses usually build up slowly."))
        if r["model"] == "subscription" and not r["monthly_churn"]:
            W.append(("HIGH", f"{r['name']}: no churn. Every subscription business loses customers."))
        if r["model"] == "subscription" and not r["cac"]:
            W.append(("MED", f"{r['name']}: customers cost nothing to acquire. Check that marketing is in the fixed costs."))
        if u.get("ltv_cac") and u["ltv_cac"] < 3:
            W.append(("MED", f"{r['name']}: LTV/CAC is {u['ltv_cac']:.1f}, under the usual rule of thumb of 3."))
        if not r["sales_tax_included"]:
            W.append(("LOW", f"{r['name']}: price treated as net of VAT/sales tax. Set sales_tax_included if customers see a tax-inclusive price."))
    if not a["staff"] and not a["owner_drawings"]:
        W.append(("HIGH", "Nobody is paid: no staff and no owner drawings. Reviewers will notice; the founder has to live."))
    names = " ".join(o["name"].lower() for t in ("fixed_costs", "startup_costs") for o in a[t])
    for word, pat in (("insurance", "insur|segur"), ("accounting or legal fees", "account|legal|gestor|book|professional|advis"),
                      ("a contingency", "conting|imprev|reserve|buffer")):
        if not re.search(pat, names):
            W.append(("LOW", f"No line for {word}. Add it or confirm it is included elsewhere."))
    if a["working_capital"]["receivable_days"] == 0:
        W.append(("LOW", "Customers are assumed to pay at once. Right for a till, wrong for invoices."))
    if not a["tax"]["profit_tax_rate"]:
        W.append(("LOW", "Profit tax is zero."))
    capex = sum(o["amount"] for o in a["startup_costs"])
    if capex:
        W.append(("LOW", f"VAT/sales-tax timing is not modelled. If you pay VAT on the {c(capex)} of start-up costs and reclaim it later, you need that cash in between."))
    unstated = [e for e in a["ledger"] if e["basis"] == "unstated"]
    if unstated:
        W.append(("MED", f"{len(unstated)} of {len(a['ledger'])} inputs have no stated basis: " + "; ".join(e["label"] for e in unstated[:6]) + ("; ..." if len(unstated) > 6 else "")))
    nosrc = [e for e in a["ledger"] if e["basis"] in ("quoted", "sourced") and not e["source"]]
    if nosrc:
        W.append(("MED", f"{len(nosrc)} inputs claim evidence but name no source: " + "; ".join(e["label"] for e in nosrc[:6])))
    soft = [e for w, e in R["rank"][:5] if e["basis"] in ("guess", "estimate", "unstated") and w < 0]
    if soft:
        W.append(("MED", "Results lean most on unproven inputs. Validate first: " + "; ".join(e["label"] for e in soft)))
    if max(abs(x) for x in L["balance"]) > .01:
        W.append(("HIGH", "The balance sheet does not balance: this is a bug in the model, do not use the results."))
    return sorted(W, key=lambda w: ("HIGH", "MED", "LOW").index(w[0]))


def table(head, rows):
    esc = lambda x: str(x).replace("|", "\\|").replace("\n", " ")
    return "\n".join(["| " + " | ".join(map(esc, head)) + " |", "|" + "|".join([" --- "] + [" ---: "] * (len(head) - 1)) + "|"]
                     + ["| " + " | ".join(map(esc, r)) + " |" for r in rows])


def summary(a, R):
    """Flat {token: text}. render_plan.py puts these into the plan so prose and model cannot disagree."""
    L, T, c = R["L"], {}, lambda v: money(a, v)
    mon = lambda m: f"month {m} ({label(a, m)})" if m else "not reached in the forecast"
    pct = lambda n, d: f"{n / d:.0%}" if d else "n/a"
    nY = a["months"] // 12
    ann = {k: years(a, L, k) for k in ("revenue", "variable", "gross", "acquisition", "staff", "fixed", "oneoff", "ebitda", "grants",
                                       "depreciation", "interest", "tax", "profit", "principal", "capex", "drawings", "netcash")}
    ds = lambda d: "n/a" if d is None else f"{d:.2f}x"
    for y in range(nY):
        p = f"year{y+1}."
        for k in ("revenue", "gross", "ebitda", "profit", "staff", "fixed"):
            T[p + k] = c(ann[k][y])
        T[p + "gross_margin"], T[p + "ebitda_margin"] = pct(ann["gross"][y], ann["revenue"][y]), pct(ann["ebitda"][y], ann["revenue"][y])
        T[p + "debt_service"], T[p + "dscr"] = c(ann["interest"][y] + ann["principal"][y]), ds(R["dscr"][y])
        T[p + "closing_cash"] = c(L["cash"][y * 12 + 11])
        for i in range(len(a["revenue_streams"])):
            T[f"{p}stream{i+1}.revenue"] = c(years(a, L, f"s{i}rev")[y])
            T[f"{p}stream{i+1}.closing_units"] = f"{L[f's{i}units'][y * 12 + 11]:,.0f}"
    low, lm = lowest(L)
    T.update({"business": a["business"], "cash.low": c(low), "cash.low_month": mon(lm), "funding.need": c(R["need"]),
              "funding.need_downside": c(R["need_downside"]), "funding.raised": c(R["raised"]),
              "startup.total": c(sum(o["amount"] for o in a["startup_costs"])), "breakeven.month": mon(R["first_positive"]),
              "breakeven.monthly_revenue": c(R["breakeven"]) if R["breakeven"] else "not reachable",
              "contribution_margin": f"{R['cm']:.0%}",
              "stress.volume_drop": "none: cash already runs out" if R["volume_floor"] is None else f"{1 - R['volume_floor']:.0%}"})
    for i, u in enumerate(R["units"]):
        p = f"unit{i+1}."
        T[p + "price"], T[p + "contribution"], T[p + "margin"] = (f"{u['price']:,.2f}", f"{u['contribution']:,.2f}", f"{u['margin']:.0%}")
        if "ltv" in u:
            T[p + "ltv"] = c(u["ltv"])
        if "ltv_cac" in u:
            T[p + "ltv_cac"], T[p + "payback"] = f"{u['ltv_cac']:.1f}", f"{u['payback']:.1f} months" if u["payback"] else "never"
    H = [""] + [f"Year {y+1}" for y in range(nY)]
    pl = [("Revenue", "revenue"), ("Variable costs", "variable"), ("**Gross profit**", "gross"), ("Customer acquisition", "acquisition"),
          ("Staff", "staff"), ("Overheads", "fixed"), ("One-off costs", "oneoff"), ("**Operating profit (EBITDA)**", "ebitda"),
          ("Grants", "grants"), ("Depreciation", "depreciation"), ("Interest", "interest"), ("Tax", "tax"), ("**Net profit**", "profit")]
    T["table.annual"] = table(H, [[n] + [c(v) for v in ann[k]] for n, k in pl if any(ann[k]) or "**" in n]
                              + [["Closing cash"] + [c(L["cash"][y * 12 + 11]) for y in range(nY)]]
                              + ([["Debt cover (EBITDA / debt service)"] + [ds(d) for d in R["dscr"]]] if any(R["dscr"]) else []))
    at = lambda k, y: c(L[k][y * 12 + 11])
    T["table.balance"] = table(H, [[n] + [at(k, y) for y in range(nY)] for n, k in
                                   (("Cash", "cash"), ("Receivables", "receivables"), ("Stock", "inventory"), ("Fixed assets", "nfa"),
                                    ("Payables", "payables"))]
                               + [["Tax owed"] + [c(L["taxcum"][y * 12 + 11] - L["taxpaidcum"][y * 12 + 11]) for y in range(nY)]]
                               + [[n] + [at(k, y) for y in range(nY)] for n, k in (("Loans", "debt"), ("**Owners' equity**", "equitybal"))])
    d = lambda k, m: L[k][m - 1] - (L[k][m - 2] if m > 1 else 0)
    flows = [("Receipts from customers", lambda m: L["revenue"][m-1] - d("receivables", m)),
             ("New funding", lambda m: L["equity"][m-1] + L["draws"][m-1] + L["grants"][m-1]),
             ("Suppliers and overheads", lambda m: -(L["variable"][m-1] + L["fixed"][m-1] + d("inventory", m) - d("payables", m))),
             ("Staff", lambda m: -L["staff"][m-1]), ("Customer acquisition", lambda m: -L["acquisition"][m-1]),
             ("Start-up costs", lambda m: -(L["oneoff"][m-1] + L["capex"][m-1])),
             ("Loan payments", lambda m: -(L["interest"][m-1] + L["principal"][m-1])), ("Tax", lambda m: -L["taxpaid"][m-1]),
             ("Owner drawings", lambda m: -L["drawings"][m-1]), ("**Closing cash**", lambda m: L["cash"][m-1])]
    for y in range(nY):
        ms = range(y * 12 + 1, y * 12 + 13)
        T[f"table.cash_year{y+1}"] = table([a["currency"]] + [label(a, m).split()[0] for m in ms],
                                           [[n] + [f"{round(f(m)) or 0:,}" for m in ms] for n, f in flows if "**" in n or any(f(m) for m in ms)])
    T["table.scenarios"] = table(["Scenario", f"Year {nY} revenue", f"Year {nY} EBITDA", "Lowest cash", "When", "Lowest debt cover after year 1"],
                                 [[n, c(years(a, S, "revenue")[-1]), c(years(a, S, "ebitda")[-1]), c(lowest(S)[0]), label(a, lowest(S)[1]),
                                   ds(min((x for x in dscr(a, S)[1:] if x is not None), default=None))] for n, _, S in R["scenarios"]])
    T["table.sensitivity"] = table(["If...", "Lowest cash", "Change", f"Year {nY} EBITDA"],
                                   [[n, c(lowest(S)[0]), c(lowest(S)[0] - low), c(years(a, S, "ebitda")[-1])] for n, S in R["stresses"]])
    T["table.startup"] = table(["Start-up cost", "Amount", "Month", "Basis"], [[o["name"], c(o["amount"]), label(a, o["month"]),
                               (o.get("source") or o.get("basis") or "")] for o in a["startup_costs"]] + [["**Total**", T["startup.total"], "", ""]])
    T["table.funding"] = table(["Source of funds", "Type", "Amount", "When"], [[o["name"], o["type"], c(o["amount"]), label(a, o["month"]) if o["month"] else "existing"]
                               for o in a["funding"]] + [["**New money**", "", T["funding.raised"], ""]])

    def show(e):
        v, k = e["value"], e["key"]
        frac = k.endswith("_pct") or k in ("monthly_churn", "annual_rate", "sales_tax_included", "profit_tax_rate", "annual_increase",
                                           "annual_growth_after", "price_increase_annual", "cost_increase_annual")
        return f"{v:.1%}" if frac else f"{v:,.2f}".rstrip("0").rstrip(".")
    T["table.assumptions"] = table(["Assumption", "Value", "Basis", "Source"], [[e["label"], show(e), e["basis"], re.sub(r"(?<!\[)\b(S\d+)\b", r"[\1]", e["source"])] for e in a["ledger"]])
    T["table.validate"] = table(["Assumption", "Value", "Basis", "Change in final cash if 20% wrong", "Change in lowest cash if 20% wrong"],
                                [[e["label"], show(e), e["basis"], c(w), c(e["low"])] for w, e in R["rank"][:8] if w < -.5])
    T["chart.cash"] = chart(a, [(n, S["cash"]) for n, _, S in R["scenarios"]], "Closing cash by month")
    T["chart.revenue"] = chart(a, [("Revenue", L["revenue"]), ("Total operating costs", [r - e for r, e in zip(L["revenue"], L["ebitda"])])],
                               "Monthly revenue and operating costs")
    return T


def chart(a, series, title):
    """A line chart as inline SVG; lines are labelled and dashed so they do not depend on colour."""
    from html import escape
    W, H, x0, x1, y0, y1 = 720, 300, 70, 700, 50, 262
    vals = [v for _, s in series for v in s] + [0]
    lo, hi = min(vals), max(vals)
    raw = (hi - lo or 1) / 4
    mag = 10 ** math.floor(math.log10(raw))
    step = next(k * mag for k in (1, 2, 2.5, 5, 10) if k * mag >= raw)
    lo, hi = math.floor(lo / step) * step, math.ceil(hi / step) * step
    n = len(series[0][1])
    X, Y = lambda i: x0 + (x1 - x0) * i / (n - 1), lambda v: y1 - (y1 - y0) * (v - lo) / (hi - lo)
    o = [f'<svg viewBox="0 0 {W} {H}" role="img" aria-label="{escape(title)}" xmlns="http://www.w3.org/2000/svg" font-family="sans-serif" font-size="11">',
         f'<text x="{x0}" y="16" font-size="13" font-weight="bold" fill="#222">{escape(title)}</text>']
    v = lo
    while v <= hi + step / 2:
        o.append(f'<line x1="{x0}" x2="{x1}" y1="{Y(v):.1f}" y2="{Y(v):.1f}" stroke="{"#555" if abs(v) < step / 1e6 else "#ddd"}"/>'
                 f'<text x="{x0-6}" y="{Y(v)+4:.1f}" text-anchor="end" fill="#555">{escape(money(a, v))}</text>')
        v += step
    for i in range(0, n, 6 if n > 12 else 2):
        o.append(f'<text x="{X(i):.1f}" y="{H-14}" text-anchor="middle" fill="#555">{label(a, i+1)}</text>')
    lx = x0
    for i, (name, s) in enumerate(series):
        colour, dash = ["#1f5fa8", "#c2410c", "#2e7d32", "#6d28d9", "#444444"][i % 5], ["", "6 3", "2 3", "9 3 2 3", "1 2"][i % 5]
        o.append(f'<polyline fill="none" stroke="{colour}" stroke-width="2" stroke-dasharray="{dash}" points="'
                 + " ".join(f"{X(k):.1f},{Y(z):.1f}" for k, z in enumerate(s)) + '"/>'
                 f'<line x1="{lx}" x2="{lx+22}" y1="33" y2="33" stroke="{colour}" stroke-width="2" stroke-dasharray="{dash}"/>'
                 f'<text x="{lx+27}" y="37" fill="#222">{escape(name)}</text>')
        lx += 45 + 7 * len(name)
    return "".join(o) + "</svg>"


def workbook(a, R, path):
    L, N = R["L"], a["months"]
    A = xlsx.Sheet("Assumptions", {(1, 1): 46, (2, 2): 30, (3, 3): 14, (4, 4): 11, (5, 5): 60})
    Q = xlsx.Sheet("Monthly", {(1, 1): 34, (2, 2): 3, (3, N + 2): 11}, (5, 3))
    S = xlsx.Sheet("Seasonality", {(1, 1): 34, (2, 13): 8})
    A.put(1, 1, "Assumptions: change the blue cells and every sheet with formulas updates", kind="title")
    A.row(2, ["Item", "Input", "Value", "Basis", "Source"], "head")
    r = [3]
    led = {e["path"]: e for e in a["ledger"]}
    pcts = {"annual_growth_after", "price_increase_annual", "cost_increase_annual", "sales_tax_included", "monthly_churn", "annual_rate",
            "annual_increase", "profit_tax_rate"}

    def inp(item, key, value, path=()):
        e = led.get(path, {})
        fmt = "pct" if key.endswith("_pct") or key in pcts else "num"
        A.put(r[0], 1, item), A.put(r[0], 2, key.replace("_", " "))
        ref = A.put(r[0], 3, value, fmt, "input")
        A.put(r[0], 4, e.get("basis", "")), A.put(r[0], 5, e.get("source", ""), kind="note")
        r[0] += 1
        return ref

    def section(t):
        r[0] += 1
        A.put(r[0], 1, t, kind="bold")
        r[0] += 1
    section("Live scenario (1 = plan). Try 0.8 for sales volume.")
    X = {k: inp("Scenario", k, v) for k, v in BASE.items()}
    section("General")
    opening = inp("Opening", "opening_cash", a["opening_cash"], ("opening_cash",))
    WC = {k: inp("Working capital", k, v, ("working_capital", k)) for k, v in a["working_capital"].items() if k not in TEXT}
    TX = {k: inp("Tax", k, v, ("tax", k)) for k, v in a["tax"].items() if k not in TEXT}

    def group(title, key, fields):
        section(title)
        return [{f: inp(o["name"], f, o[f], (key, i, f)) for f in fields(o) if o.get(f) is not None} for i, o in enumerate(a[key])]
    RS = group("Revenue streams", "revenue_streams", lambda o: [
        "price", "sales_tax_included", "price_increase_annual", "start_month", "start_units", "mature_units", "months_to_mature", "annual_growth_after",
        "variable_cost_per_unit", "cost_increase_annual", "variable_cost_pct"]
        + (["starting_customers", "monthly_churn", "cac"] if o["model"] == "subscription" else ["capacity_per_month"]))
    PS = group("Staff", "staff", lambda o: list(TABLES["staff"]))
    FS = group("Overheads", "fixed_costs", lambda o: list(TABLES["fixed_costs"]))
    CS = group("Start-up costs (life 0 = expensed at once)", "startup_costs", lambda o: list(TABLES["startup_costs"]))
    GS = group("Funding", "funding", lambda o: list(TABLES["funding"]) if o["type"] == "loan" else ["amount", "month"])
    DS = group("Owner drawings", "owner_drawings", lambda o: list(TABLES["owner_drawings"]))
    S.put(1, 1, "Seasonal factors (average 1)", kind="head")
    S.row(1, "Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec".split(), "head", start=2)
    for i, o in enumerate(a["revenue_streams"]):
        S.put(i + 2, 1, o["name"])
        for j, v in enumerate(o["seasonality"]):
            S.put(i + 2, 2 + j, v, "num", "input")

    Q.put(1, 1, f"{a['business']}: monthly model ({a['currency']})", kind="title")
    for t, rr in (("Month", 2), ("Calendar", 3), ("Calendar month", 4)):
        Q.put(rr, 1, t, kind="head"), Q.put(rr, 2, "", kind="head")
    for m in range(1, N + 1):
        Q.put(2, m + 2, m, "int", "head"), Q.put(3, m + 2, label(a, m), kind="head")
        Q.put(4, m + 2, (a["start"][1] + m - 2) % 12 + 1, "int", "head")
    q, rows = [5], {}
    C = lambda m: xlsx.col(m + 2)
    mm = lambda m: f"{C(m)}$2"
    yr = lambda m: f"INT(({mm(m)}-1)/12)"
    ref = lambda k, m: f"{C(m)}{rows[k]}" if m >= 1 else "0"

    def head(t):
        Q.put(q[0], 1, t, kind="bold")
        q[0] += 1

    def line(name, key, f, bold=False, fmt="money"):
        rows[key] = q[0]
        k = "bold" if bold else "normal"
        Q.put(q[0], 1, name, kind=k)
        for m in range(1, N + 1):
            Q.put(q[0], m + 2, L[key][m - 1], fmt, k, f(m))
        q[0] += 1

    def add_up(keys):
        return lambda m: "+".join(ref(k, m) for k in keys) or "0"
    head("SALES")
    for i, (o, z) in enumerate(zip(a["revenue_streams"], RS)):
        def ramp(m, i=i, z=z):
            age = f"({mm(m)}-{z['start_month']}-{X['delay_months']}+1)"
            return (f"IF({age}<1,0,IF({z['months_to_mature']}<=1,{z['mature_units']},{z['start_units']}+({z['mature_units']}-{z['start_units']})"
                    f"*MIN(1,({age}-1)/MAX(1,{z['months_to_mature']}-1)))*(1+{z['annual_growth_after']})^(MAX(0,{age}-{z['months_to_mature']})/12)"
                    f"*INDEX(Seasonality!$B${i+2}:$M${i+2},1,{C(m)}$4)*{X['volume']})")
        k = f"s{i}"
        if o["model"] == "subscription":
            line(f"{o['name']}: new customers", k + "new", ramp, fmt="num")
            rows[k + "units"] = q[0]
            line(f"{o['name']}: customers", k + "units",
                 lambda m: f"{ref(k + 'units', m-1) if m > 1 else z['starting_customers']}*(1-{z['monthly_churn']})+{ref(k + 'new', m)}", fmt="num")
        else:
            line(f"{o['name']}: units", k + "units", (lambda m: f"MIN({ramp(m)},{z['capacity_per_month']})") if "capacity_per_month" in z else ramp, fmt="num")
    head("PROFIT AND LOSS")
    n = len(RS)
    for i, z in enumerate(RS):
        line(a["revenue_streams"][i]["name"], f"s{i}rev", lambda m: f"{ref(f's{i}units', m)}*{z['price']}/(1+{z['sales_tax_included']})*(1+{z['price_increase_annual']})^{yr(m)}*{X['price']}")
    line("Revenue", "revenue", add_up([f"s{i}rev" for i in range(n)]), True)
    for i, z in enumerate(RS):
        line(f"Variable costs: {a['revenue_streams'][i]['name']}", f"s{i}var", lambda m:
             f"({ref(f's{i}units', m)}*{z['variable_cost_per_unit']}*(1+{z['cost_increase_annual']})^{yr(m)}+{ref(f's{i}rev', m)}*{z['variable_cost_pct']})*{X['variable_costs']}")
    line("Total variable costs", "variable", add_up([f"s{i}var" for i in range(n)]))
    line("Gross profit", "gross", lambda m: f"{ref('revenue', m)}-{ref('variable', m)}", True)
    subs = [i for i in range(n) if a["revenue_streams"][i]["model"] == "subscription"]
    for i in subs:
        line(f"Acquisition: {a['revenue_streams'][i]['name']}", f"s{i}acq", lambda m: f"{ref(f's{i}new', m)}*{RS[i]['cac']}*{X['variable_costs']}")
    line("Customer acquisition", "acquisition", add_up([f"s{i}acq" for i in subs]))

    def recurring(z, amount, mult):
        end = lambda m: f",{mm(m)}<={z['end_month']}" if "end_month" in z else ""
        return lambda m: f"IF(AND({mm(m)}>={z['start_month']}{end(m)}),{amount}*(1+{z['annual_increase']})^{yr(m)}{mult},0)"
    for i, z in enumerate(PS):
        line(a["staff"][i]["name"], f"p{i}", recurring(z, f"{z['annual_salary']}/12*{z['headcount']}*(1+{z['on_cost_pct']})", f"*{X['fixed_costs']}"))
    line("Total staff", "staff", add_up([f"p{i}" for i in range(len(PS))]))
    for i, z in enumerate(FS):
        line(a["fixed_costs"][i]["name"], f"f{i}", recurring(z, z["monthly"], f"*{X['fixed_costs']}"))
    line("Total overheads", "fixed", add_up([f"f{i}" for i in range(len(FS))]))
    at = lambda z, m: f"IF({mm(m)}={z['month']},{z['amount']},0)"
    summed = lambda parts: "+".join(parts) or "0"
    exp = [z for z, o in zip(CS, a["startup_costs"]) if not o["life_years"]]
    cap = [z for z, o in zip(CS, a["startup_costs"]) if o["life_years"]]
    pick = lambda t: [z for z, o in zip(GS, a["funding"]) if o["type"] == t]
    line("One-off start-up expenses", "oneoff", lambda m: f"({summed([at(z, m) for z in exp])})*{X['startup_costs']}")
    line("Operating profit (EBITDA)", "ebitda", lambda m: f"{ref('gross', m)}-{ref('acquisition', m)}-{ref('staff', m)}-{ref('fixed', m)}-{ref('oneoff', m)}", True)
    line("Grants", "grants", lambda m: summed([at(z, m) for z in pick("grant")]))
    line("Depreciation", "depreciation", lambda m: "(" + summed([
        f"IF(AND({mm(m)}>={z['month']},{mm(m)}<{z['month']}+{z['life_years']}*12),{z['amount']}/({z['life_years']}*12),0)" for z in cap]) + f")*{X['startup_costs']}")
    loans = pick("loan")
    lnames = [o["name"] for o in a["funding"] if o["type"] == "loan"]
    base = q[0]
    for i in range(len(loans)):   # loan rows sit together, so interest can refer to last month's balance
        for j, x in enumerate(("draw", "int", "prin", "bal")):
            rows[f"l{i}{x}"] = base + i * 4 + j
    for i, z in enumerate(loans):
        before = lambda m: ref(f"l{i}bal", m - 1) if m > 1 else f"IF({z['month']}=0,{z['amount']},0)"
        line(f"{lnames[i]}: drawn", f"l{i}draw", lambda m: at(z, m))
        line(f"{lnames[i]}: interest", f"l{i}int", lambda m: f"{before(m)}*{z['annual_rate']}/12")
        line(f"{lnames[i]}: repaid", f"l{i}prin", lambda m: f"IF(AND({mm(m)}-{z['month']}>{z['grace_months']},{mm(m)}-{z['month']}<={z['term_months']}),"
             f"MIN({before(m)},PMT({z['annual_rate']}/12,{z['term_months']}-{z['grace_months']},-{z['amount']})-{ref(f'l{i}int', m)}),0)")
        line(f"{lnames[i]}: balance", f"l{i}bal", lambda m: f"{before(m)}+{ref(f'l{i}draw', m)}-{ref(f'l{i}prin', m)}")
    for nm, k, x in (("Loans drawn", "draws", "draw"), ("Interest", "interest", "int"), ("Loan principal repaid", "principal", "prin"), ("Loans outstanding", "debt", "bal")):
        line(nm, k, add_up([f"l{i}{x}" for i in range(len(loans))]))
    line("Profit before tax", "pbt", lambda m: f"{ref('ebitda', m)}+{ref('grants', m)}-{ref('depreciation', m)}-{ref('interest', m)}")
    line("Cumulative profit before tax", "cumpbt", lambda m: f"SUM($C{rows['pbt']}:{ref('pbt', m)})")
    line("Cumulative tax charge", "taxcum", lambda m: f"{TX['profit_tax_rate']}*MAX(0,{ref('cumpbt', m)})")
    line("Tax charge", "tax", lambda m: f"{ref('taxcum', m)}-{ref('taxcum', m-1)}")
    line("Net profit", "profit", lambda m: f"{ref('pbt', m)}-{ref('tax', m)}", True)
    head("CASH FLOW")

    def lagged(days, f):
        return lambda m: "+".join(f"MAX(0,MIN(1,({days})/30-{i}))*{f(m-i)}" for i in range(6) if m - i >= 1)
    line("Receivables", "receivables", lagged(f"{WC['receivable_days']}+{X['extra_receivable_days']}", lambda m: ref("revenue", m)))
    line("Stock", "inventory", lambda m: f"{ref('variable', min(m + 1, N))}*{WC['inventory_days']}/30")
    line("Payables", "payables", lagged(WC["payable_days"], lambda m: f"({ref('variable', m)}+{ref('fixed', m)})"))
    line("Working capital movement", "wcmove", lambda m: f"({ref('receivables', m-1)}-{ref('receivables', m)})+({ref('inventory', m-1)}-{ref('inventory', m)})+({ref('payables', m)}-{ref('payables', m-1)})")
    rows["taxpaidcum"] = q[0] + 1
    line("Tax paid", "taxpaid", lambda m: f"IF(MOD({mm(m)}-{TX['payment_month']},12)=0,MAX(0,INDEX($C{rows['taxcum']}:{C(N)}{rows['taxcum']},1,MAX(1,{mm(m)}-{TX['payment_month']}))-{ref('taxpaidcum', m-1)}),0)" if m > 12 else "0")
    line("Cumulative tax paid", "taxpaidcum", lambda m: f"{ref('taxpaidcum', m-1)}+{ref('taxpaid', m)}")
    line("Equipment and fit-out", "capex", lambda m: f"({summed([at(z, m) for z in cap])})*{X['startup_costs']}")
    line("Equity in", "equity", lambda m: summed([at(z, m) for z in pick("equity")]))
    for i, z in enumerate(DS):
        line(a["owner_drawings"][i]["name"], f"d{i}", recurring(z, z["monthly"], ""))
    line("Owner drawings", "drawings", add_up([f"d{i}" for i in range(len(DS))]))
    line("Net cash movement", "netcash", lambda m: "+".join(ref(k, m) for k in ("ebitda", "grants", "wcmove", "equity", "draws"))
         + "".join("-" + ref(k, m) for k in ("taxpaid", "capex", "interest", "principal", "drawings")))
    line("Closing cash", "cash", lambda m: f"{ref('cash', m-1) if m > 1 else opening}+{ref('netcash', m)}", True)
    head("BALANCE SHEET")
    line("Fixed assets", "nfa", lambda m: f"{ref('nfa', m-1)}+{ref('capex', m)}-{ref('depreciation', m)}")
    old = "".join(f"-IF({z['month']}=0,{z['amount']},0)" for z in loans)
    line("Owners' equity", "equitybal", lambda m: f"{ref('equitybal', m-1) if m > 1 else opening + old}+{ref('equity', m)}+{ref('profit', m)}-{ref('drawings', m)}")
    line("Check (must be 0)", "balance", lambda m: f"ROUND({ref('cash', m)}+{ref('receivables', m)}+{ref('inventory', m)}+{ref('nfa', m)}-{ref('payables', m)}"
         f"-({ref('taxcum', m)}-{ref('taxpaidcum', m)})-{ref('debt', m)}-{ref('equitybal', m)},2)")

    nY = N // 12
    Y = xlsx.Sheet("Annual", {(1, 1): 34, (2, nY + 1): 14})
    Y.put(1, 1, f"{a['business']}: annual summary ({a['currency']})", kind="title")
    Y.row(2, [""] + [f"Year {y+1}" for y in range(nY)], "head")
    rr, yrow = 3, {}
    for nm, k in (("Revenue", "revenue"), ("Variable costs", "variable"), ("Gross profit", "gross"), ("Customer acquisition", "acquisition"),
                  ("Staff", "staff"), ("Overheads", "fixed"), ("One-off costs", "oneoff"), ("Operating profit (EBITDA)", "ebitda"), ("Grants", "grants"),
                  ("Depreciation", "depreciation"), ("Interest", "interest"), ("Tax", "tax"), ("Net profit", "profit"), ("Loan principal repaid", "principal"),
                  ("Equipment and fit-out", "capex"), ("Owner drawings", "drawings")):
        b = "bold" if k in ("gross", "ebitda", "profit") else "normal"
        Y.put(rr, 1, nm, kind=b)
        for y, v in enumerate(years(a, L, k)):
            Y.put(rr, y + 2, v, "money", b, f"SUM(Monthly!{C(y*12+1)}{rows[k]}:{C(y*12+12)}{rows[k]})")
        yrow[k] = rr
        rr += 1
    Y.put(rr, 1, "Closing cash", kind="bold"), Y.put(rr + 1, 1, "Lowest cash in the year"), Y.put(rr + 2, 1, "Debt cover (EBITDA / debt service)")
    for y in range(nY):
        cc = xlsx.col(y + 2)
        Y.put(rr, y + 2, L["cash"][y * 12 + 11], "money", "bold", f"Monthly!{C(y*12+12)}{rows['cash']}")
        Y.put(rr + 1, y + 2, min(L["cash"][y * 12:y * 12 + 12]), "money", "normal", f"MIN(Monthly!{C(y*12+1)}{rows['cash']}:{C(y*12+12)}{rows['cash']})")
        svc = f"({cc}{yrow['interest']}+{cc}{yrow['principal']})"
        Y.put(rr + 2, y + 2, R["dscr"][y], "ratio", "normal", f'IF({svc}<0.005,"n/a",{cc}{yrow["ebitda"]}/{svc})')

    Z = xlsx.Sheet("Scenarios", {(1, 1): 40, (2, 6): 20})
    Z.put(1, 1, "Scenarios and stress tests", kind="title")
    Z.put(2, 1, "Fixed results from the last build. To test your own, change the live scenario on Assumptions.", kind="note")
    Z.row(4, ["Case", f"Year {nY} revenue", f"Year {nY} EBITDA", "Lowest cash", "Lowest cash month"], "head")
    for i, (nm, cs) in enumerate([(n_, x) for n_, _, x in R["scenarios"]] + R["stresses"][1:]):
        Z.row(5 + i, [nm, years(a, cs, "revenue")[-1], years(a, cs, "ebitda")[-1], lowest(cs)[0], label(a, lowest(cs)[1])], fmt="money")
    K = xlsx.Sheet("Checks", {(1, 1): 10, (2, 2): 130})
    K.row(1, ["Level", "Point to resolve (from the last build)"], "head")
    for i, w in enumerate(R["warnings"]):
        K.row(2 + i, w)
    xlsx.write(path, [Y, Q, A, S, Z, K])


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("command", choices=("check", "build"))
    ap.add_argument("assumptions")
    ap.add_argument("--out", default="out")
    o = ap.parse_args(argv)
    try:
        a = normalise(json.loads(Path(o.assumptions).read_text(encoding="utf-8")))
    except (InputError, json.JSONDecodeError, OSError) as e:
        print(f"Cannot use {o.assumptions}:\n{e}", file=sys.stderr)
        return 2
    R = analyse(a)
    T = summary(a, R)
    print(f"{a['business']} ({a['currency']}, {a['months']} months from {label(a, 1)})\n\n{T['table.annual']}\n")
    for t, k in (("Lowest cash", "cash.low"), ("  when", "cash.low_month"), ("Money needed, base", "funding.need"), ("Money needed, worst scenario", "funding.need_downside"),
                 ("New money in the plan", "funding.raised"), ("First sustained operating profit", "breakeven.month"),
                 ("Break-even revenue per month", "breakeven.monthly_revenue"), ("Sales can fall before cash runs out", "stress.volume_drop")):
        print(f"{t}: {T[k]}")
    print(f"\n{T['table.scenarios']}\n\n{T['table.sensitivity']}\n\nInputs that matter most\n{T['table.validate']}\n\nPoints to resolve")
    for w in R["warnings"]:
        print(f"[{w[0]}] {w[1]}")
    if o.command == "build":
        out = Path(o.out)
        out.mkdir(parents=True, exist_ok=True)
        workbook(a, R, out / "financial-model.xlsx")
        (out / "summary.json").write_text(json.dumps(T, indent=1, ensure_ascii=False), encoding="utf-8")
        md = [f"# {a['business']}: financials"] + [f"## {k[6:].replace('_', ' ').capitalize()}\n\n{v}" for k, v in T.items() if k.startswith("table.")]
        (out / "financials.md").write_text("\n\n".join(md) + "\n", encoding="utf-8")
        print(f"\nWrote financial-model.xlsx, summary.json and financials.md to {out}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
