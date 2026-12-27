# Plan formats

Check first whether the reader has their own template. If so, theirs wins.

| Reader | Wants to know | Length | Lead with |
|---|---|---|---|
| Founder | Should I do it? | 3 to 8 pages | Verdict, what must be true, cheapest tests |
| Bank | Will I be repaid if it goes badly? | 12 to 25 | Experience, cash flow, debt cover, security, own money |
| Equity investor | Can it become very big, and why this team? | 8 to 15, plus a deck | Problem, traction, why now, market from the bottom up, economics |
| Grant | Does it meet our aims, and will it be delivered? | Their form | Their criteria, in their order and words |
| Visa | Is it real, funded and useful here? | Their rules | Funds, jobs, contracts, credentials; with a lawyer |
| Partner, landlord | Will you last and pay? | 5 to 8 | Track record, funding, commitments |

## Standard structure

Follows the sections the US Small Business Administration lists, with a risk section and an evidence trail added. Drop or merge what doesn't apply. Use `#` for each section: these become the contents page.

1. **Executive summary** (1 page, written last). The business in one sentence. Customer and problem. Proof. The market in one line. The team in one line. Key figures. What is asked for and what it buys. The biggest risk and the answer to it.
2. **The business.** What it does, stage, legal form, location, goals with dates.
3. **Customers and market.** Who buys, how they solve it today, evidence from real conversations or sales, size from the bottom up, what is changing and why now.
4. **Competition.** Table of real alternatives with prices. What customers complain about. Your position and why it holds.
5. **Offer and pricing.** What is sold, price against alternatives, what one sale earns.
6. **Marketing and sales.** Channels, cost per customer, first 90 days, who does it. Must produce the customer numbers in the model.
7. **Operations.** How it runs, premises, suppliers, capacity, licences, timeline with dates and dependencies.
8. **People.** What each person has done that matters here. Gaps, and how they get filled. Who does what.
9. **Finances.** Key assumptions in words, then `{{table.annual}}`, `{{chart.cash}}`, break-even, `{{table.scenarios}}`, `{{table.sensitivity}}`.
10. **Funding.** Need, `{{table.startup}}`, `{{table.funding}}`, terms asked, repayment or milestone, what happens if sales are late.
11. **Risks.** The five to seven that matter: likelihood, effect, early sign, response, owner. "Competition" is not a risk; "the chain opens its approved site 300 m away in spring" is.
12. **Next steps.** 90 days, with dates, owners and points where you would stop.
13. **Appendix.** `{{table.cash_year1}}`, `{{table.balance}}`, `{{table.assumptions}}`, CVs, quotes, then **Sources** as the last heading, with the `[S1]:` lines.

## By reader

**Bank.** Projections of up to five years are normal, with the first year by month or quarter; an existing business adds three to five years of accounts. Show use of funds by item. Address the bad case directly. Avoid talk of explosive growth: a lender shares the downside and not the upside. US SBA and UK Start Up Loans specifics are in `evidence.md`; check them, since they change.

**Investor.** Order: purpose, problem, solution, why now, market, competition and alternatives, business model, team, financials, vision (Sequoia's outline). Few seasoned investors believe a start-up's five-year forecast, so make the assumptions and the economics of one customer the centre. Show what the money proves.

**Grant.** Copy the scoring criteria into a checklist and answer each under its own heading. Keep costs inside the eligible categories.

**Visa.** Requirements are legal and change often. Research the exact current route at the official source, and have a lawyer check the plan.

## One-page verdict

For "is this worth it?":

```markdown
# <Idea>: <Go | Go if... | Test first | Don't>
**Why**, in three sentences.
**The numbers**: money needed, monthly break-even in customers, year 3 profit, most you could lose.
**What has to be true**: 3 or 4 conditions, each with today's evidence.
**What I'd do in the next 30 days**: cheapest tests first, each with a pass mark.
**What would change my mind**
```

## Front matter

```markdown
---
title: Example Coffee & Beans
subtitle: Business plan for a €60,000 loan
author: Founder's name
date: January 2027
confidentiality: Confidential
lang: en
contents: Contents
page: A4
---
```

`lang` and `contents` (the heading of the contents page) let the plan be in any language. `page` can be `letter`.
