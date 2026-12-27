# business-plan

**A skill that teaches Claude to build a business plan like an experienced advisor:** interview the founder, research real competitors and costs, calculate the numbers, challenge them, and write a sourced plan for a bank, an investor, a grant or the founder's own decision.

AI-written plans tend to share three faults: numbers nobody can trace, claims nobody checked, and optimism nobody challenged. This skill works against each one:

- **The numbers are calculated.** A Python model works out profit, cash, balance sheet, loans, break-even and stress tests. The plan takes its figures from the model, so the two can't disagree.
- **Outside facts carry a source.** Claude has to open a page before citing it, and writes "not found" when it can't find something. The renderer refuses placeholders and undefined citations.
- **You get a verdict before you get a document:** go, go if, test first, or don't.

## Install

```bash
git clone https://github.com/micu-miracoli/business-plan ~/.claude/skills/business-plan
```

Start a new Claude Code session and ask in plain words:

- "I want to open a padel club in Valencia. Would it work, and how much money do I need?"
- "The bank wants a business plan and projections for a €60k loan"
- "Here's my plan. Tear it apart like an investor would."
- "Do me a cash-flow forecast for my cleaning company"

## What you get

| File | Contents |
|---|---|
| `business-plan.pdf`, `.html` | The plan, with charts, tables and sources |
| `financial-model.xlsx` | Monthly model with live formulas: change a blue cell and it recalculates |
| `research.md` | Findings, with links, dates and what couldn't be found |
| `assumptions.json` | Every input, marked as quoted, sourced, estimate or guess |

## What's inside

```
SKILL.md               Workflow, principles and routing
references/            Loaded only when the task needs them
  interview.md           what to ask, in what order, and warning signs
  research.md            competitors, market size, costs, rules, reliability
  financials.md          model format, its limits, how to read the results
  business-types.md      sales drivers and hidden costs by type of business
  plan-formats.md        structure for each kind of reader
  review.md              how to test a plan, yours or someone else's
  evidence.md            the studies and sources behind the advice
scripts/
  model.py               the financial model and its warnings
  xlsx.py                writes the Excel workbook
  render_plan.py         checks the plan, then makes HTML and PDF
assets/                An example input file (invented numbers)
evals/                 Three test cases for the skill itself
```

## Try the model alone

Python 3.9 or newer, no packages:

```bash
python3 scripts/model.py build assets/assumptions.example.json --out out
```

A PDF needs Chrome, Chromium or Edge. Without one, open the HTML and print it.

## Tests

```bash
python3 -m unittest discover scripts/tests
```

With `pip install formulas openpyxl`, two more tests recalculate the workbook with a separate program and compare it with the Python results. Without those packages they are skipped.

These tests cover the code. They don't measure how much the skill improves Claude. The cases in [`evals/`](evals) are for that, and no results are published yet. Run them with `claude plugin eval .` (billed model runs).

## Limits

- VAT timing, leases, several currencies and personal income tax are not modelled.
- Generated tables have English labels.
- Loan rules and benchmarks in `references/evidence.md` were checked in December 2026 and will age.
- This isn't legal, tax or investment advice. Have a local professional confirm those parts, and check every figure before you rely on it.

## Contributing

Corrections to sources, benchmarks for more countries and new business types are welcome. Please link a source for any figure, add a test for any change to the model, and don't include real businesses' confidential data. If you change a calculation in `run()`, change the matching formula in `workbook()`: the tests compare them.

## License

[MIT](LICENSE)
