"""
AXT Inc (NASDAQ: AXTI) — Three-Statement Model & Valuation
Input data module.

Sources (web research, June 17, 2026): SEC filings (FY2023/24/25 10-Ks, Q1'26 10-Q),
BusinessWire/GlobeNewswire earnings releases, semiconductor-today, Reuters, Motley Fool
transcripts, and financial aggregators. Full sourcing in research/data_notes.md and
research/research_report.md.

Units: US$ THOUSANDS unless noted (matches SEC reporting). FY = calendar year (Dec 31).
Historical income-statement & balance-sheet figures are audited/as-reported and tie out;
a handful of sub-line splits are reasoned (flagged in research notes).
Workbook convention: BLUE font = input/assumption, BLACK = formula/calc/actual.
"""

AS_OF = "June 17, 2026"
TICKER = "AXTI"
NAME = "AXT, Inc."

# ----------------------------------------------------------------------------
# MARKET DATA (mid-June 2026 — stock is extremely volatile; beta ~2.9)
# ----------------------------------------------------------------------------
MARKET = {
    "ref_price": 93.04,          # June 16, 2026 close (-16% that day from $112.01)
    "price_note": "June 16 '26 close; 52-wk $1.80–$143.16; +~500% YTD; very volatile",
    "wk52_high": 143.16,         # all-time high May 26, 2026
    "wk52_low": 1.80,
    "shares_out": 64.5,          # M, post April-2026 $550M raise (~63.7–65.4M range)
    "pref_shares": 0.883,        # Series A preferred (M) — immaterial
    # Pro-forma net cash for valuation bridge (post April-2026 raise)
    "cash_2025_end": 120.266,    # cash & equivalents Dec 31 2025
    "restricted_2025": 8.1,
    "raise_net_2026": 540.0,     # April 2026 raise, net (gross $550–632.5M)
    "total_debt": 69.0,          # short-term China bank loans (incl curr LTD), Mar'26
    "nci_pct": 0.145,            # minority economic interest in Tongmei (~14.5%)
    "beta": 2.9,
}

ANALYSTS = {
    "rating": "Buy / Moderate Buy", "n_analysts": 5,
    "mean_pt": 88.0, "median_pt": 90.0, "high_pt": 125.0, "low_pt": 72.0,
    "rev_2026E": 115.0, "rev_2027E": 200.0,   # consensus: FY26 ~$100-120M, FY27 ~$200M
    "pt_walk": "Northland $90→$125 (Jun3); Wedbush $8.5→$93; Craig-Hallum $10→$95; "
               "B.Riley $9→$73 (Neutral); Needham Buy→Hold",
}

# ----------------------------------------------------------------------------
# HISTORICAL INCOME STATEMENT (GAAP, $000s).  FY2023A / FY2024A / FY2025A
# All lines tie: NetInclNCI = Pretax - Tax;  NetToAXT = NetInclNCI - NCI_loss.
# Operating income shown press-release style (= Gross profit - R&D - SG&A);
# equity-in-JV income shown as a separate line below operating income.
# ----------------------------------------------------------------------------
HIST_YEARS = [2023, 2024, 2025]
IS_HIST = {
    "revenue":        [75795, 99361, 88326],
    "cogs":           [62477, 75525, 77084],
    "gross_profit":   [13318, 23836, 11242],     # margins 17.6% / 24.0% / 12.7%
    "rnd":            [12081, 14543,  9049],
    "sga":            [22806, 24096, 24169],
    "op_income":      [-21569, -14803, -21976],   # = GP - R&D - SG&A
    "equity_jv":      [1900,  3400,   765],        # equity in income of unconsol. JVs
    "interest_other": [1476,  166,    -333],       # net interest + other (plug to pretax)
    "pretax":         [-18193, -11237, -21544],
    "tax":            [1000,  1300,  1658],        # provision (subtracted)
    "net_incl_nci":   [-19193, -12537, -23202],
    "nci":            [-1312, -900,  -1942],        # loss attributable to NCI
    "net_to_axt":     [-17881, -11637, -21260],
    "eps":            [-0.42, -0.27, -0.49],
    "wtd_shares":     [42800, 43100, 43700],
    # peak-cycle reference (FY2022) for normalization context
    "peak_2022": {"rev": 141100, "gm": 0.37, "ni": 15800, "rev_2021": 137400, "gm_2021": 0.348},
}

# FY2025 revenue by product line ($000s); Q1'26 actuals show the InP mix shift
REV_MIX = {
    "labels": ["Indium Phosphide (InP)", "Gallium Arsenide (GaAs)", "Germanium (Ge)", "Raw materials (JV)"],
    "fy2025": [28000, 22000, 9178, 29148],     # InP/GaAs/Ge est; raw=33% of 88,326
    "q1_2026": [13600, 5400, 200, 7600],        # Q1'26 actual (InP >50% of total)
}

QUARTERLY = {
    "labels":   ["Q1'25", "Q2'25", "Q3'25", "Q4'25", "Q1'26"],
    "revenue":  [19400, 18000, 28000, 23000, 26887],
    "ng_gm":    [-0.061, 0.082, 0.224, 0.215, 0.296],
    "inp_rev":  [None, 3600, 13100, 8000, 13600],
    "inp_backlog": [None, None, 49000, 60000, 100000],
}

# ----------------------------------------------------------------------------
# HISTORICAL BALANCE SHEET (GAAP, $000s).  Dec 31 2024A / Dec 31 2025A
# Equity section uses TOTAL NCI (redeemable + non-redeemable). Everything ties:
#  Total assets = Total liab + AXT equity + Total NCI.
# ----------------------------------------------------------------------------
BS_YEARS = [2024, 2025]
BS_HIST = {
    "cash_sti":        [22833, 120266],   # cash & equivalents (no separate STI at YE)
    "restricted":      [10978, 8100],
    "accounts_rec":    [25640, 26849],
    "inventory":       [85077, 81651],
    "prepaid_other":   [13744, 9690],
    "total_ca":        [158272, 246556],
    "ppe_net":         [158000, 161860],
    "rou_asset":       [2000, 1982],
    "other_lt_assets": [21042, 23353],     # incl long-term investments
    "total_assets":    [339314, 433751],
    "accounts_pay":    [12356, 14000],
    "accrued_other":   [14556, 16000],
    "st_debt":         [47264, 55930],     # short-term China bank loans
    "total_cl":        [74176, 85930],
    "lt_lease_other":  [10230, 13170],     # noncurrent leases + other LT liab
    "total_liab":      [84406, 99100],
    "axt_equity":      [216331, 273290],
    "total_nci":       [38577, 61361],     # redeemable + non-redeemable NCI
}

# ----------------------------------------------------------------------------
# HISTORICAL CASH FLOW (GAAP, $000s).  Display only (projections start fresh).
# ----------------------------------------------------------------------------
CF_HIST = {
    "dep_amort": [8722, 9000, 9000],
    "sbc":       [2200, 2500, 2700],
    "cfo":       [3403, -12100, -12800],
    "capex":     [-10475, -4400, -6000],
    "cfi":       [-2604, -4400, 255],
    "cff":       [8600, -536, 107100],      # FY25 incl Dec'25 $95.2M net raise
}

# Q1 2026 (3 mo ended Mar 31 2026), $000s — for reference / continuity
Q1_2026 = {
    "revenue": 26887, "cogs": 18937, "gross_profit": 7950, "gm": 0.296,
    "rnd": 3012, "sga": 6551, "op_income": -1613, "net_to_axt": -1558,
    "eps": -0.03, "wtd_shares": 53319, "cfo": -11700, "inventory": 90200,
}

# ----------------------------------------------------------------------------
# FORECAST HORIZON — 10 explicit years (heavy InP capacity build → harvest)
# ----------------------------------------------------------------------------
FCST_YEARS = [2026, 2027, 2028, 2029, 2030, 2031, 2032, 2033, 2034, 2035]
N_FCST = len(FCST_YEARS)

# ---- BASE CASE drivers (10-year vectors) ----
DRIVERS_BASE = {
    # Revenue growth by product line (InP = AI/data-center engine; decelerates to TAM)
    "g_inp":   [0.90, 0.80, 0.45, 0.25, 0.15, 0.10, 0.08, 0.06, 0.05, 0.04],
    "g_gaas":  [0.07, 0.08, 0.07, 0.06, 0.05, 0.04, 0.04, 0.03, 0.03, 0.03],
    "g_ge":    [0.04, 0.06, 0.06, 0.05, 0.04, 0.03, 0.03, 0.03, 0.02, 0.02],
    "g_raw":   [0.08, 0.10, 0.08, 0.06, 0.05, 0.05, 0.04, 0.04, 0.03, 0.03],
    # Consolidated GAAP gross margin (mix shift to InP + utilization → ~40% peak/target)
    "gross_margin": [0.27, 0.32, 0.355, 0.375, 0.385, 0.39, 0.395, 0.40, 0.40, 0.40],
    # Operating expense
    "rnd_pct_sales": [0.10, 0.09, 0.085, 0.08, 0.08, 0.075, 0.075, 0.07, 0.07, 0.07],
    "sga_growth":    [0.05, 0.10, 0.10, 0.08, 0.07, 0.06, 0.05, 0.05, 0.04, 0.04],
    "equity_jv":     [1000, 1500, 2000, 2500, 3000, 3000, 3000, 3000, 3000, 3000],  # JV income recovery
    # Capex ($000s) — mgmt guide: ~$30M(26), ~$100M(27), $220-250M greenfield(28-29), then taper to maintenance
    "capex":   [30000, 90000, 110000, 90000, 60000, 50000, 48000, 47000, 48000, 50000],
    "dep_pct_prior_ppe": 0.10,    # D&A as % of prior-year net PP&E (~10-yr life)
    # Working capital (days) — substrate biz carries very high inventory; improves with scale/InP mix
    "dso": [90, 90, 88, 88, 85, 85, 85, 85, 85, 85],
    "dio": [340, 320, 300, 285, 270, 260, 255, 250, 250, 250],
    "dpo": [65, 65, 65, 65, 65, 65, 65, 65, 65, 65],
    # Below-the-line & other
    "cash_yield": 0.040,      # interest earned on beginning cash & ST investments
    "debt_rate":  0.038,      # interest on China bank loans
    "tax_rate":   0.15,       # blended China/US (low NOLs early years)
    "nci_share":  0.135,      # % of consolidated net income attributable to NCI
    "prepaid_growth": 0.05, "accrued_growth": 0.05, "other_lt_growth": 0.03,
}

# ---- DCF assumptions (base) ----
DCF = {
    "wacc": 0.12,             # high: small-cap, China/policy risk, beta ~2.9 (partly offset by ~$600M cash)
    "rf": 0.043, "erp": 0.055, "beta_used": 1.7,   # normalized beta (vs 2.9 trailing)
    "cost_of_debt_at": 0.032, "debt_weight": 0.05,  # ~all-equity capital structure
    "terminal_growth": 0.035,
    "exit_ev_sales": 5.0,     # terminal EV/Sales (mature compound-semi materials)
    "tv_blend": 0.5,          # weight on (normalized) Gordon-growth TV; rest = exit-multiple TV
    "mid_year": True,
}

# ---- SCENARIOS: overrides vs base ----
SCENARIOS = {
    "bull": {
        "desc": "AI-optical InP inflects; US permits flow; capacity doubles on schedule; "
                "InP TAM expands well beyond third-party estimates; margins → ~42%.",
        "prob": 0.25,
        "g_inp": [1.20, 1.00, 0.65, 0.40, 0.28, 0.18, 0.13, 0.10, 0.08, 0.06],
        "gross_margin": [0.30, 0.36, 0.40, 0.42, 0.42, 0.42, 0.42, 0.42, 0.42, 0.42],
        "capex": [30000, 110000, 150000, 150000, 110000, 85000, 75000, 70000, 70000, 75000],
        "wacc": 0.105, "exit_ev_sales": 7.5, "terminal_growth": 0.04,
    },
    "base": {"desc": "Structural InP ramp plays out but permit timing caps near-term; "
                     "revenue ~17% below Street FY27; margins build to 40% target.",
             "prob": 0.50},
    "bear": {
        "desc": "Permit bottleneck persists / US permits denied; AI-optical competition & "
                "InP price normalization; margins stall ~30%; greenfield over-built.",
        "prob": 0.25,
        "g_inp": [0.35, 0.25, 0.15, 0.10, 0.08, 0.06, 0.05, 0.04, 0.03, 0.03],
        "gross_margin": [0.22, 0.25, 0.28, 0.29, 0.30, 0.30, 0.30, 0.30, 0.30, 0.30],
        "capex": [30000, 70000, 70000, 55000, 45000, 42000, 42000, 42000, 42000, 44000],
        "wacc": 0.14, "exit_ev_sales": 3.0, "terminal_growth": 0.03,
    },
}

# ----------------------------------------------------------------------------
# COMPARABLE COMPANIES (mid-June 2026)
# tier: core = compound-semi substrate/materials; optical = AI optical; context = loose/n.m.
# ----------------------------------------------------------------------------
COMPS = [
    # ticker, name, mktcap($B), EV($B), P/S_TTM, EV/Sales_TTM, GM, rev_growth, tier, note
    ["IQE",  "IQE plc",       0.98,  0.95,  7.4,  7.4,  0.014, -0.176, "core",
        "Purest pure-play: compound-semi epiwafers; thin margin, declining rev"],
    ["WOLF", "Wolfspeed",     2.55,  3.05,  3.5,  4.2, -0.27,  -0.061, "core",
        "SiC substrates/devices; post-Ch.11 turnaround, negative margin"],
    ["MTSI", "MACOM",        28.0,  27.6,  27.0, 25.7, 0.547,  0.326, "core",
        "RF/microwave/analog incl InP & GaAs; profitable, +33% growth"],
    ["COHR", "Coherent",     74.9,  75.9,  11.3, 11.5, 0.37,   0.23,  "optical",
        "Photonics/optical/lasers + materials; reportedly an AXT customer"],
    ["LITE", "Lumentum",     69.0,  73.0,  32.7, 27.6, 0.408,  0.21,  "optical",
        "Optical transceivers/lasers; extreme AI multiple"],
    ["INDI", "indie Semi",    1.1,   1.36, 3.9,  5.0,  0.49,  -0.05,  "context",
        "Auto mixed-signal/ADAS + photonics; different end-market"],
    ["SMTOY","Sumitomo Elec",49.0,  60.0,  1.82, 1.96, 0.207,  0.09,  "context",
        "#1 InP/GaAs substrate maker but huge conglomerate; loose anchor"],
    ["POET", "POET Tech",     2.40,  1.98,  1700, 1400, 0.0,   24.95, "context",
        "Pre-revenue optical interposer; multiples not meaningful"],
]
# EV/Sales applied to AXT forward (FY2027E) revenue. Comp median ~9.5x; AXT given a
# growth/scarcity premium in base/bull (still a steep discount to its current ~37x).
COMP_APPLIED_EV_SALES = {"bear": 6.0, "base": 14.0, "bull": 20.0}
COMP_APPLY_YEAR_IDX = 1     # index into FCST_YEARS -> 2027E (NTM+1 basis)

# 12-month price-target weighting: stock trades on multiples near-term (comps weighted),
# DCF is the intrinsic-value / downside anchor.
PT_WEIGHTS = {"dcf": 0.25, "comps": 0.75}

AXTI_CURRENT_MULTIPLES = {"ps_ttm": 65.0, "ev_sales_ttm": 60.0, "ev_sales_fy27": 37.0}
INP_TAM = {"tam_2025": 198.0, "tam_2026": 221.0, "tam_2031": 386.0, "cagr": 0.117}

SCENARIO_WEIGHTS = {"bull": 0.25, "base": 0.50, "bear": 0.25}
