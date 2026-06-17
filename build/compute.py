"""
AXTI model compute engine — replicates the workbook formula logic in Python so we can
(1) validate the balance sheet ties, and (2) tune drivers / read out valuation before
building the formatted Excel.  Run:  python3 build/compute.py
"""
import copy
import model_data as D

THOUSAND = 1.0  # work in $000s throughout, convert to $M for display


def merge_drivers(scenario):
    dr = copy.deepcopy(D.DRIVERS_BASE)
    sc = D.SCENARIOS.get(scenario, {})
    for k, v in sc.items():
        if k in dr:
            dr[k] = v
    wacc = sc.get("wacc", D.DCF["wacc"])
    exit_mult = sc.get("exit_ev_sales", D.DCF["exit_ev_sales"])
    g_term = sc.get("terminal_growth", D.DCF["terminal_growth"])
    capex = sc.get("capex", dr["capex"])
    dr["capex"] = capex
    return dr, wacc, exit_mult, g_term


def compute(scenario="base"):
    dr, wacc, exit_mult, g_term = merge_drivers(scenario)
    n = D.N_FCST
    yrs = D.FCST_YEARS

    # ---------- REVENUE BUILD ----------
    inp0, gaas0, ge0, raw0 = D.REV_MIX["fy2025"]
    inp, gaas, ge, raw, rev = [], [], [], [], []
    for t in range(n):
        pi = inp0 if t == 0 else inp[t-1]
        pg = gaas0 if t == 0 else gaas[t-1]
        pe = ge0 if t == 0 else ge[t-1]
        pr = raw0 if t == 0 else raw[t-1]
        inp.append(pi*(1+dr["g_inp"][t]))
        gaas.append(pg*(1+dr["g_gaas"][t]))
        ge.append(pe*(1+dr["g_ge"][t]))
        raw.append(pr*(1+dr["g_raw"][t]))
        rev.append(inp[t]+gaas[t]+ge[t]+raw[t])

    # ---------- INCOME STATEMENT ----------
    gm = dr["gross_margin"]
    gp = [rev[t]*gm[t] for t in range(n)]
    cogs = [rev[t]-gp[t] for t in range(n)]
    rnd = [rev[t]*dr["rnd_pct_sales"][t] for t in range(n)]
    sga0 = D.IS_HIST["sga"][-1]  # 24169
    sga = []
    for t in range(n):
        base = sga0 if t == 0 else sga[t-1]
        sga.append(base*(1+dr["sga_growth"][t]))
    opinc = [gp[t]-rnd[t]-sga[t] for t in range(n)]
    eqjv = dr["equity_jv"]

    # PP&E and D&A (need before interest? no — interest uses cash). Compute PP&E/D&A here.
    ppe0 = D.BS_HIST["ppe_net"][-1]  # 161860
    capex = dr["capex"]
    dep, ppe = [], []
    for t in range(n):
        base_ppe = ppe0 if t == 0 else ppe[t-1]
        dep.append(base_ppe*dr["dep_pct_prior_ppe"])
        ppe.append(base_ppe + capex[t] - dep[t])

    # SBC
    sbc = [D.CF_HIST["sbc"][-1]*(1.05**(t+1)) for t in range(n)]

    # Working capital levels
    dso, dio, dpo = dr["dso"], dr["dio"], dr["dpo"]
    ar = [rev[t]/365*dso[t] for t in range(n)]
    inv = [cogs[t]/365*dio[t] for t in range(n)]
    ap = [cogs[t]/365*dpo[t] for t in range(n)]
    prepaid0 = D.BS_HIST["prepaid_other"][-1]      # 9690
    accrued0 = D.BS_HIST["accrued_other"][-1]      # 16000
    prepaid, accrued = [], []
    for t in range(n):
        pb = prepaid0 if t == 0 else prepaid[t-1]
        ab = accrued0 if t == 0 else accrued[t-1]
        prepaid.append(pb*(1+dr["prepaid_growth"]))
        accrued.append(ab*(1+dr["accrued_growth"]))

    def nwc(t):
        return ar[t]+inv[t]+prepaid[t]-ap[t]-accrued[t]
    nwc_prev0 = (D.BS_HIST["accounts_rec"][-1]+D.BS_HIST["inventory"][-1] +
                 D.BS_HIST["prepaid_other"][-1]-D.BS_HIST["accounts_pay"][-1] -
                 D.BS_HIST["accrued_other"][-1])

    # Debt path: 2025 end 55,930 -> step to 69,000 in 2026, then flat
    debt = []
    for t in range(n):
        debt.append(69000.0)
    debt_prev0 = D.BS_HIST["st_debt"][-1]  # 55930

    # Cash path & interest (non-circular: interest on beginning cash + raise)
    cash0 = D.BS_HIST["cash_sti"][-1]      # 120266 (Dec 2025)
    raise_amt = [0.0]*n
    raise_amt[0] = D.MARKET["raise_net_2026"]*1000.0   # $540M -> 540000 ($000s)
    restricted = D.BS_HIST["restricted"][-1]
    yield_, drate, tax_rate, nci_share = dr["cash_yield"], dr["debt_rate"], dr["tax_rate"], dr["nci_share"]

    cash_begin, cash_end = [], []
    int_inc, int_exp, pretax, tax, net_incl, nci_amt, net_axt = [], [], [], [], [], [], []
    axt_eq, tot_nci = [], []
    cfo, cfi, cff, dcash = [], [], [], []
    axt_eq0 = D.BS_HIST["axt_equity"][-1]   # 273290
    nci0 = D.BS_HIST["total_nci"][-1]       # 61361

    for t in range(n):
        cb = cash0 if t == 0 else cash_end[t-1]
        cash_begin.append(cb)
        # interest income on beginning cash + this year's raise (raise mostly held in cash)
        ii = (cb + raise_amt[t]) * yield_
        ie = (debt_prev0 if t == 0 else debt[t-1]) * drate
        int_inc.append(ii); int_exp.append(ie)
        pt = opinc[t] + eqjv[t] + ii - ie
        pretax.append(pt)
        tx = max(0.0, pt)*tax_rate
        tax.append(tx)
        ni = pt - tx
        net_incl.append(ni)
        nci_t = ni*nci_share
        nci_amt.append(nci_t)
        net_axt.append(ni - nci_t)
        # cash flow
        dnwc = nwc(t) - (nwc_prev0 if t == 0 else nwc(t-1))
        o = ni + dep[t] + sbc[t] - dnwc
        i = -capex[t]
        ddebt = (debt[t]-debt_prev0) if t == 0 else (debt[t]-debt[t-1])
        f = raise_amt[t] + ddebt
        cfo.append(o); cfi.append(i); cff.append(f)
        dc = o+i+f
        dcash.append(dc)
        cash_end.append(cb+dc)
        # equity roll
        ae = (axt_eq0 if t == 0 else axt_eq[t-1]) + net_axt[t] + raise_amt[t] + sbc[t]
        axt_eq.append(ae)
        nc = (nci0 if t == 0 else tot_nci[t-1]) + nci_t
        tot_nci.append(nc)

    shares = [D.MARKET["shares_out"]*1000*(1.005**t) for t in range(n)]  # $000s of shares? keep as M*1000
    eps = [net_axt[t]/(D.MARKET["shares_out"]*1000*(1.005**t)) for t in range(n)]

    # ---------- BALANCE SHEET & TIE CHECK ----------
    rou = D.BS_HIST["rou_asset"][-1]
    other_lta = D.BS_HIST["other_lt_assets"][-1]
    lease_other = D.BS_HIST["lt_lease_other"][-1]
    tot_assets, tot_liab, tot_eq, check = [], [], [], []
    for t in range(n):
        ta = cash_end[t]+restricted+ar[t]+inv[t]+prepaid[t]+ppe[t]+rou+other_lta
        tl = ap[t]+accrued[t]+debt[t]+lease_other
        te = axt_eq[t]+tot_nci[t]
        tot_assets.append(ta); tot_liab.append(tl); tot_eq.append(te)
        check.append(ta-(tl+te))

    # ---------- UNLEVERED FCF & DCF ----------
    nopat = [(opinc[t]+eqjv[t])*(1-tax_rate) for t in range(n)]
    fcf = []
    for t in range(n):
        dnwc = nwc(t) - (nwc_prev0 if t == 0 else nwc(t-1))
        fcf.append(nopat[t]+dep[t]-capex[t]-dnwc)
    # mid-year discounting
    df = [1/((1+wacc)**(t+0.5)) for t in range(n)]
    pv_fcf = [fcf[t]*df[t] for t in range(n)]
    # Normalized terminal FCF: in perpetuity capex = D&A (maintenance), NWC grows at g.
    term_nopat = nopat[-1]*(1+g_term)
    term_fcf = term_nopat - g_term*nwc(n-1)
    tv_gordon = term_fcf/(wacc-g_term)
    tv_exit = rev[-1]*exit_mult
    tv = D.DCF["tv_blend"]*tv_gordon + (1-D.DCF["tv_blend"])*tv_exit
    pv_tv = tv*df[-1]
    ev = sum(pv_fcf)+pv_tv

    # equity bridge ($000s).  Net cash today (start-2026) + raise; NCI excludes parent raise.
    net_cash_start = cash0 - debt_prev0           # 120266 - 55930
    bridge_cash = net_cash_start + raise_amt[0]    # + 540000
    nci_pct = D.MARKET["nci_pct"]
    tongmei_net_cash = net_cash_start              # pre big parent raise ~ Tongmei's
    nci_value = nci_pct*(ev + tongmei_net_cash)
    eq_to_axt = ev + bridge_cash - nci_value
    px = eq_to_axt/(D.MARKET["shares_out"]*1000)

    # comps valuation (apply EV/Sales to FY2027E revenue)
    yidx = D.COMP_APPLY_YEAR_IDX
    comp_mult = D.COMP_APPLIED_EV_SALES.get(scenario, D.COMP_APPLIED_EV_SALES["base"])
    comp_ev = rev[yidx]*comp_mult
    comp_eq = comp_ev + bridge_cash - nci_pct*(comp_ev+tongmei_net_cash)
    comp_px = comp_eq/(D.MARKET["shares_out"]*1000)

    return dict(scenario=scenario, rev=rev, inp=inp, gp=gp, gm=gm, opinc=opinc,
                net_axt=net_axt, eps=eps, fcf=fcf, capex=capex, dep=dep, ppe=ppe,
                cash_end=cash_end, ev=ev, pv_fcf=sum(pv_fcf), pv_tv=pv_tv, tv=tv,
                eq_to_axt=eq_to_axt, px=px, comp_px=comp_px, wacc=wacc,
                exit_mult=exit_mult, g_term=g_term, check=check, nci_value=nci_value,
                bridge_cash=bridge_cash, net_incl=net_incl, cfo=cfo, tot_assets=tot_assets,
                nopat=nopat, nwc_last=nwc(n-1), comp_ev=comp_ev, comp_eq=comp_eq,
                net_cash_start=net_cash_start, tongmei_net_cash=tongmei_net_cash)


def M(x):
    return x/1000.0


if __name__ == "__main__":
    for sc in ["bear", "base", "bull"]:
        r = compute(sc)
        print(f"\n===== {sc.upper()} =====  WACC {r['wacc']:.1%}  exit {r['exit_mult']}x  g {r['g_term']:.1%}")
        print("Revenue $M:   ", [round(M(x)) for x in r["rev"]])
        print("InP rev $M:   ", [round(M(x)) for x in r["inp"]])
        print("Gross mgn:    ", [f"{g:.0%}" for g in r["gm"]])
        print("Op inc $M:    ", [round(M(x)) for x in r["opinc"]])
        print("Net to AXT $M:", [round(M(x)) for x in r["net_axt"]])
        print("EPS $:        ", [round(e, 2) for e in r["eps"]])
        print("Capex $M:     ", [round(M(x)) for x in r["capex"]])
        print("Unlev FCF $M: ", [round(M(x)) for x in r["fcf"]])
        print("Cash end $M:  ", [round(M(x)) for x in r["cash_end"]])
        print(f"PV(FCF) ${M(r['pv_fcf']):.0f}M  PV(TV) ${M(r['pv_tv']):.0f}M  EV ${M(r['ev']):.0f}M")
        print(f"NCI value ${M(r['nci_value']):.0f}M  Equity-to-AXT ${M(r['eq_to_axt']):.0f}M")
        print(f"==> DCF px/sh ${r['px']:.2f}   Comps px/sh ${r['comp_px']:.2f}")
        print(f"BS tie max |error| $000s: {max(abs(c) for c in r['check']):.4f}")

    wts = D.SCENARIO_WEIGHTS
    blended = sum(compute(s)["px"]*wts[s] for s in ["bull", "base", "bear"])
    blended_c = sum(compute(s)["comp_px"]*wts[s] for s in ["bull", "base", "bear"])
    pt = D.PT_WEIGHTS["dcf"]*blended + D.PT_WEIGHTS["comps"]*blended_c
    px = D.MARKET["ref_price"]
    print(f"\nProb-weighted DCF (intrinsic): ${blended:.2f}   Prob-weighted Comps: ${blended_c:.2f}")
    print(f"==> 12-MONTH PRICE TARGET (25% DCF / 75% comps): ${pt:.2f}")
    print(f"    vs current ${px}  =>  {(pt/px-1)*100:+.0f}% ;  52wk high ${D.MARKET['wk52_high']}")
    print(f"Weights: {wts}")
