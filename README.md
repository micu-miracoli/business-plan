# business-plan

A Claude skill that interviews you about a business, researches competitors, prices, costs and rules, builds a financial model, challenges it, and writes a sourced plan for a bank, an investor, a grant or yourself.

## Install

```bash
ln -s "$(pwd)" ~/.claude/skills/business-plan
```

Start a new session and describe your idea, or type `/business-plan`.

## What you get

- `financial-model.xlsx`: monthly profit, cash and balance sheet with live formulas. Change a blue cell and it recalculates.
- `business-plan.pdf` and `.html`: every financial figure comes from the model, every outside fact has a source.
- `research.md` and `assumptions.json`: where each number came from, and which are still guesses.

## Requirements

Python 3.9 or newer, no packages. A PDF needs Chrome, Chromium or Edge; without one, print the HTML. Research needs web access.

## Tests

```bash
python3 -m unittest discover scripts/tests
```

The two tests that recalculate the workbook independently also need `pip install formulas openpyxl`, and are skipped without them. `evals/` holds three test conversations for `claude plugin eval`; these are billed model runs.

## Limits

It doesn't model VAT timing, leases, several currencies or personal income tax. It isn't legal, tax or investment advice: have a local professional confirm those parts.
