# Financial model

Contents: choosing inputs · file format · what the model does and doesn't do · reading the results · funding · figures for the plan

## Choosing inputs

**Sales.** Pick the drivers that match how the business really sells (`business-types.md`). Then cross-check three ways: from demand (people × conversion), from capacity (the most you could serve × realistic use), and from comparables (what a similar business achieves). Use the lowest one you can't argue away.

**Build-up.** New businesses start slowly. Use a competitor's or the founder's evidence for the ramp. Without any, 12 to 24 months to a mature level is a safer start than three.

**Costs.** Overheads are more predictable than sales, so there is little excuse for gaps. Include everything on the checklist in `research.md`, and staff to cover opening hours, holidays and sickness.

**Optimism.** Founders overshoot, reliably (figures in `evidence.md`). So: the base case should be one you would bet on at even odds, not the hoped-for one. Late opening is the scenario that most often breaks a physical business, because rent and wages run without sales.

## File format

Amounts are in one currency. Months count from 1, and month 1 is the first month money is spent, not opening day. Percentages are fractions (`0.21`). Any number can be plain or `{"value": 19, "basis": "sourced", "source": "S4"}`. A `basis` and `source` on the item cover all its numbers. Unknown keys are rejected, so typos can't pass silently.

| Key | Fields (**required**) |
|---|---|
| top level | `business`, `currency`, **`start`** "YYYY-MM", `months` (12 to 60, whole years), `opening_cash`, `minimum_cash`, `dscr_target` |
| `revenue_streams[]` | `name`, `model` (`units` or `subscription`), **`price`**, `sales_tax_included` (0.21 if customers see a VAT-inclusive price), **`mature_units`** per month, `start_units`, `start_month`, `months_to_mature`, `annual_growth_after`, `price_increase_annual`, `variable_cost_per_unit`, `variable_cost_pct` (of net price), `cost_increase_annual`, `seasonality` (12 factors, January first) |
| ... `units` only | `capacity_per_month`: sales are capped there |
| ... `subscription` only | `starting_customers`, `monthly_churn`, `cac`. Here `start_units` and `mature_units` are **new customers per month**, not total |
| `staff[]` | `name`, **`annual_salary`** per full-time person, `headcount` (0.5 is fine), **`on_cost_pct`** (employer contributions), `start_month`, `end_month`, `annual_increase` |
| `fixed_costs[]` | `name`, **`monthly`**, `start_month`, `end_month`, `annual_increase` |
| `startup_costs[]` | `name`, **`amount`**, `month`, `life_years` (equipment and fit-out; leave out or 0 for costs expensed at once) |
| `funding[]` | `name`, **`type`** (`equity`, `loan`, `grant`), **`amount`**, `month` (0 for a loan that already exists; put cash in hand in `opening_cash`), `annual_rate`, `term_months` (total, including grace), `grace_months` (interest only) |
| `owner_drawings[]` | As `fixed_costs`. For owners who take profit instead of a salary; not a cost, but it leaves the bank |
| `working_capital` | `receivable_days`, `payable_days`, `inventory_days` (each at most 150) |
| `tax` | `profit_tax_rate`, `payment_month` (months after year end) |
| `scenarios` | Named sets of `volume`, `price`, `variable_costs`, `fixed_costs`, `startup_costs` (multipliers), `delay_months`, `extra_receivable_days` (at most 30) |

Write scenarios as stories, not as "minus 20%": "opens three months late and a second café opens nearby". The defaults are only a starting point.

## What it does and doesn't do

It covers monthly profit, cash, balance sheet, annuity loans, tax with losses carried forward, and lagged payments. In the workbook, `Monthly` and `Annual` are live formulas driven by the blue cells in `Assumptions`, including a live scenario block at the top. `Scenarios` and `Checks` are fixed results from the last build.

Say so in the plan if one of these matters, and adjust by hand or with a professional:

- **VAT timing isn't modelled.** Prices are netted, but VAT paid on a big fit-out can tie up cash for months. Work it out and add it to the funding need.
- Plan years are treated as tax years; there are no allowances, instalments or loss limits. Personal income tax for sole traders is not included.
- A rental deposit has to go in `startup_costs`, where it counts as an expense, though it may come back.
- Annual plans paid upfront, deposits from customers, leases and several currencies are not modelled. An existing business's opening stock, equipment and debtors aren't either.

## Reading the results

- **Lowest cash** (from the first funding onward) matters more than year-end profit. Businesses close when the bank is empty, often while growing.
- **Money needed** is the deepest hole with no new funding. The amount raised should cover the bad scenario, or the plan should say what gets cut and when.
- **Break-even** covers staff, overheads and owner drawings. In customers per day means more to a founder than in euros, so translate it.
- **Debt cover (DSCR)** is EBITDA ÷ (interest + principal). 1.25x is a common comfort level; the programme's own rule wins. It is shown before owner drawings and tax, so for an owner living off drawings, check that too.
- **Sales can fall X% before cash runs out** is the most useful line for a nervous reader. Under about 15%, the plan is fragile.
- **LTV/CAC** of 3 is a rule of thumb. Payback in months matters more for a business short of cash, and LTV built on guessed churn is a guess.
- The **ranking of inputs** is the founder's to-do list: check the top ones that are still guesses.

If results look wonderful, suspect the inputs first. Compare the EBITDA margin with the sector's.

## Funding

List uses line by line, then match sources. Lenders reject "working capital" with no detail. Match the term to what it buys: equipment over its life, not on a credit card. Show the founder's own money.

Investors ask a different question: which milestone does the money reach, and does that make the next round possible? Plan 18 to 24 months of runway including delay. Don't quote a valuation without real comparables.

## Figures for the plan

Tokens are the keys of `out/summary.json`:

- `{{yearN.revenue}}`, `.gross`, `.gross_margin`, `.ebitda`, `.ebitda_margin`, `.profit`, `.staff`, `.fixed`, `.debt_service`, `.dscr`, `.closing_cash`, `{{yearN.stream1.revenue}}`, `{{yearN.stream1.closing_units}}`
- `{{cash.low}}`, `{{cash.low_month}}`, `{{funding.need}}`, `{{funding.need_downside}}`, `{{funding.raised}}`, `{{startup.total}}`, `{{breakeven.month}}`, `{{breakeven.monthly_revenue}}`, `{{contribution_margin}}`, `{{stress.volume_drop}}`
- `{{unit1.price}}`, `.contribution`, `.margin`, `.ltv`, `.ltv_cac`, `.payback`
- `{{table.annual}}`, `.balance`, `.cash_year1`, `.scenarios`, `.sensitivity`, `.startup`, `.funding`, `.assumptions`, `.validate`
- `{{chart.cash}}`, `{{chart.revenue}}`

Table labels are in English. For a plan in another language, translate the tables from `out/financials.md` into `plan.md` at the end, once the numbers are final.
