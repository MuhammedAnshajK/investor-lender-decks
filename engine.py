"""Calculation engine. Mirrors the Excel formulas written by build_models.py, so the
workbook and the decks show the same numbers (build_models.py checks this)."""

YEARS = ["FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027F", "FY2028F", "FY2029F", "FY2030F", "FY2031F"]
NH, NF = 4, 5
SCN = ["base", "down", "up"]
SCN_NAME = {"base": "Base", "down": "Downside", "up": "Upside"}


def run(c, scn="base"):
    segs = c["segments"]
    shock = c["cost_shock"][scn]
    rev = []      # per segment, 9 years
    vcost = []
    util_all, price_all = [], []
    for s in segs:
        if s["type"] == "cap":
            util = s["util"]["hist"] + s["util"][scn]
            price = list(s["price"]["hist"])
            for _ in range(NF):
                price.append(price[-1] * (1 + s["price"]["g"][scn]))
            r = [s["units"][i] * util[i] * price[i] * s["factor"] for i in range(9)]
            util_all.append(util)
            price_all.append(price)
        else:
            pct = s["pct"]["hist"] + s["pct"][scn]
            r = [pct[i] * rev[s["of"]][i] for i in range(9)]
            util_all.append(pct)
            price_all.append(None)
        rev.append(r)
        vcost.append([r[i] * (s["varcost"] + (shock if i >= NH else 0)) for i in range(9)])
    revenue = [sum(x[i] for x in rev) for i in range(9)]
    var_total = [sum(x[i] for x in vcost) for i in range(9)]
    u0 = segs[0]["units"]
    fixed = list(c["fixed"]["hist"])
    for k in range(NF):
        i = NH + k
        fixed.append(c["fixed"]["hist"][-1] * (1 + c["fixed"]["g"]) ** (k + 1)
                     + c["fixed"]["per_new_unit"] * (u0[i] - u0[NH - 1]))
    ebitda = [revenue[i] - var_total[i] - fixed[i] for i in range(9)]

    # capex and PP&E (forecast only)
    capex_g = c["capex_growth"]
    capex_m = [revenue[NH + k] * c["maint_capex"] for k in range(NF)]
    gross_open, da_f, net_ppe = [], [], []
    g, acc = c["gross_ppe"], c["acc_dep"]
    for k in range(NF):
        gross_open.append(g)
        d = g * c["da"]["rate"]
        da_f.append(d)
        g += capex_g[k] + capex_m[k]
        acc += d
        net_ppe.append(g - acc)
    da = c["da"]["hist"] + da_f

    # debt
    d0 = c["debt"]
    L = c["loan"]
    ex_open, ex_rep, ex_close, ex_int = [], [], [], []
    ln_open, ln_rep, ln_close, ln_int = [], [], [], []
    bal = d0["open"]
    lb = 0.0
    for k in range(NF):
        ex_open.append(bal)
        rep = min(d0["repay"][k], bal)
        ex_rep.append(rep)
        ex_int.append(bal * d0["rate"])
        bal -= rep
        ex_close.append(bal)
        draw = L["amount"] if k == 0 else 0.0
        o = lb + draw
        ln_open.append(o)
        rp = L["amount"] * L["repay"][k]
        ln_rep.append(rp)
        ln_int.append(o * L["rate"])
        lb = o - rp
        ln_close.append(lb)
    interest = c["interest_hist"] + [ex_int[k] + ln_int[k] for k in range(NF)]
    principal = [ex_rep[k] + ln_rep[k] for k in range(NF)]
    debt_close = [ex_close[k] + ln_close[k] for k in range(NF)]

    ebt = [ebitda[i] - da[i] - interest[i] for i in range(9)]
    taxr = c["tax"] + [c["tax_rate"]] * NF
    tax = [max(ebt[i], 0) * taxr[i] for i in range(9)]
    ni = [ebt[i] - tax[i] for i in range(9)]

    wc = c["wc"]
    nwc = [revenue[i] * wc["rec"] / 365 + var_total[i] * wc["inv"] / 365 - var_total[i] * wc["pay"] / 365
           for i in range(9)]
    dnwc = [nwc[NH + k] - nwc[NH + k - 1] for k in range(NF)]

    E = c["equity"]
    eq_net = [E["amount"] * (1 - E["fee"]) if k == 0 else 0 for k in range(NF)]
    loan_net = [L["amount"] * (1 - L["fee"]) if k == 0 else 0 for k in range(NF)]
    cfads, net_cf, cash = [], [], []
    cb = c["cash"]
    for k in range(NF):
        i = NH + k
        cf = ebitda[i] - tax[i] - dnwc[k] - capex_m[k]
        cfads.append(cf)
        n = cf - capex_g[k] - interest[i] - principal[k] + eq_net[k] + loan_net[k]
        net_cf.append(n)
        cb += n
        cash.append(cb)
    ds = [interest[NH + k] + principal[k] for k in range(NF)]
    dscr = [cfads[k] / ds[k] if ds[k] else None for k in range(NF)]
    lev = [(debt_close[k] - cash[k]) / ebitda[NH + k] for k in range(NF)]
    gross_lev = [debt_close[k] / ebitda[NH + k] for k in range(NF)]
    icr = [ebitda[NH + k] / interest[NH + k] if interest[NH + k] else None for k in range(NF)]

    out = dict(
        years=YEARS, seg_names=[s["name"] for s in segs], seg_rev=rev, revenue=revenue,
        var_cost=var_total, fixed=fixed, ebitda=ebitda,
        margin=[ebitda[i] / revenue[i] for i in range(9)], da=da, interest=interest, ebt=ebt,
        tax=tax, net_income=ni, units=u0, util=util_all[0], price=price_all[0],
        capex_growth=capex_g, capex_maint=capex_m, dnwc=dnwc, cfads=cfads,
        debt_service=ds, principal=principal, dscr=dscr, net_lev=lev, gross_lev=gross_lev, icr=icr,
        debt_close=debt_close, cash=cash, net_ppe=net_ppe, net_cf=net_cf,
        loan_close=ln_close, existing_close=ex_close,
    )
    dscr_valid = [x for x in dscr if x is not None]
    out["min_dscr"] = min(dscr_valid) if dscr_valid else None
    out["max_lev"] = max(lev)
    out["min_cash"] = min(cash)
    out["cfads_cushion"] = 1 - 1 / out["min_dscr"] if out["min_dscr"] else None
    if c["kind"] == "investor":
        post = E["pre"] + E["amount"]
        stake = E["amount"] / post
        ev = c["exit_multiple"] * ebitda[-1]
        eqv = ev - debt_close[-1] + cash[-1]
        proceeds = stake * eqv
        moic = proceeds / E["amount"]
        out.update(post=post, stake=stake, exit_ev=ev, exit_equity=eqv, proceeds=proceeds,
                   moic=moic, irr=moic ** (1 / 5) - 1,
                   entry_ev_ebitda=(E["pre"] + d0["open"] - c["cash"]) / ebitda[NH - 1])
    else:
        recv = revenue[NH] * wc["rec"] / 365
        coll = net_ppe[0] + 0.5 * recv
        out.update(collateral=coll, coll_ppe=net_ppe[0], coll_recv=0.5 * recv,
                   ltv=debt_close[0] / coll, asset_cover=coll / debt_close[0])
    return out


def run_all(c):
    return {s: run(c, s) for s in SCN}


if __name__ == "__main__":
    from companies import COMPANIES
    for c in COMPANIES:
        r = run_all(c)
        b = r["base"]
        print(f"\n== {c['name']} ({c['kind']})")
        print("rev  ", " ".join(f"{x:7.1f}" for x in b["revenue"]))
        print("ebitda", " ".join(f"{x:7.1f}" for x in b["ebitda"]))
        print("margin", " ".join(f"{x:7.1%}" for x in b["margin"]))
        print("ni   ", " ".join(f"{x:7.1f}" for x in b["net_income"]))
        print("cash  ", " ".join(f"{x:7.1f}" for x in b["cash"]))
        print("debt  ", " ".join(f"{x:7.1f}" for x in b["debt_close"]))
        print("dscr  ", " ".join(f"{x:7.2f}" if x else "   n/a " for x in b["dscr"]))
        print("lev   ", " ".join(f"{x:7.2f}" for x in b["net_lev"]))
        for s in ["base", "down", "up"]:
            x = r[s]
            extra = (f"MOIC {x['moic']:.2f}x IRR {x['irr']:.1%} stake {x['stake']:.1%} entry {x['entry_ev_ebitda']:.1f}x"
                     if c["kind"] == "investor" else f"LTV {x['ltv']:.0%} cover {x['asset_cover']:.2f}x")
            print(f"  {s:5} rev31 {x['revenue'][-1]:6.1f} ebitda31 {x['ebitda'][-1]:5.1f} minDSCR {x['min_dscr']:.2f} "
                  f"maxLev {x['max_lev']:.2f} minCash {x['min_cash']:6.1f} {extra}")
