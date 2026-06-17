# AXT, Inc. (NASDAQ: AXTI) — Three-Statement Model & Valuation

An equity-research three-statement model and valuation for **AXT, Inc.**, a maker of
compound-semiconductor substrates (indium phosphide, gallium arsenide, germanium) that
has become a momentum vehicle for the AI data-center optical-interconnect theme.

**Headline call:** **Underperform (Sell)** · 12-month price target **$40** vs. ~**$93** market
(−57%). DCF intrinsic value **~$17**; bull-case ceiling **~$60**. The shares discount an
indium-phosphide TAM expansion beyond even our bull scenario.

The full write-up is in [`research/research_report.md`](research/research_report.md); the
model is [`output/AXTI_Three_Statement_Model.xlsx`](output/AXTI_Three_Statement_Model.xlsx).

---

## The workbook (`output/AXTI_Three_Statement_Model.xlsx`)
A designed, **live** model — forecast cells are Excel formulas tied to the Assumptions tab,
so flexing any blue input recomputes the statements, DCF and price target. Nine tabs:

| Tab | Contents |
|---|---|
| **Cover** | Recommendation, price target, market snapshot, scenario table, thesis-in-one-screen |
| **Investment Thesis** | The six-point thesis, catalysts, and why we differ from the Street |
| **Assumptions** | Every driver (revenue growth by product, margins, opex, working-capital days, capex, WACC, multiples). Blue = editable input |
| **Income Statement** | 2023A–2025A actuals + 2026E–2035E (live), with the InP-led revenue build |
| **Balance Sheet** | Linked to IS & cash flow; ties to zero by construction |
| **Cash Flow** | Derived from the IS and balance-sheet deltas |
| **DCF** | Unlevered FCF, 10-yr explicit + terminal (normalized Gordon blended with exit multiple), mid-year; WACC × terminal-growth sensitivity grid |
| **Comparables** | 8 peers (compound-semi substrate, AI optical, context) + implied relative value |
| **Scenarios** | Bull / base / bear across both lenses, probability-weighted price target, football-field chart |

### Why these methods
AXT is capital-intensive with low free-cash-flow conversion, so a **DCF** (10 explicit years to
capture the InP capacity build-out and harvest) is the right discipline for intrinsic value,
while **forward EV/Sales comps** reflect how the stock actually trades near-term. The 12-month
target blends them (relative-value-anchored); scenario analysis frames the wide range of outcomes
driven by Chinese export-permit timing and the size of the InP TAM.

## How the project was built (in stages)
1. **Research & data** — multi-source web research (SEC 10-K/10-Q, earnings releases,
   transcripts, Reuters/semiconductor-today) for audited historicals, market data, analyst
   coverage, qualitative drivers, and comparables. Captured in `research/`.
2. **Model engine & validation** — a Python engine (`build/compute.py`) that replicates the
   workbook logic, ties the balance sheet to zero, and lets us tune drivers before building.
3. **Valuation** — DCF (with sensitivity), comparable companies, and probability-weighted
   scenarios → price target.
4. **Workbook design** — a formatted, formula-linked Excel model (`build/build_axti_model.py`).
5. **Verification** — the saved workbook is re-evaluated cell-by-cell with the `formulas`
   library and reconciled to the engine (balance sheet ties; all valuation outputs match).

## Rebuilding
```bash
pip install openpyxl
cd build
python3 compute.py            # prints statements, ties, scenarios, price target
python3 build_axti_model.py   # writes ../output/AXTI_Three_Statement_Model.xlsx
```

## Repository layout
```
build/   model_data.py        # all inputs/assumptions (audited historicals + drivers)
         compute.py           # Python model engine (validation + tuning)
         style_helpers.py     # workbook styling
         build_axti_model.py  # workbook builder
research/ data_notes.md       # data + sourcing trail
          research_report.md  # the equity-research note (insight & thesis)
output/  AXTI_Three_Statement_Model.xlsx
```

## Key figures (as of June 17, 2026)
- FY2025: revenue $88.3M (−11% y/y), GAAP net loss −$21.3M / −$0.49; gross margin 12.7%.
- Q1'26: revenue $26.9M (+39% y/y), InP >50% of revenue, InP backlog >$100M, Q2'26 guided to profit.
- Pro-forma: ~64.5M shares, ~$600M net cash (post April-2026 $550M raise), ~$6B EV, ~60× TTM sales.

---
*Educational/illustrative only; not investment advice. Built from public data gathered via web
research; verify against primary SEC filings before use. The author has no position.*
