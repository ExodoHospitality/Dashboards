"""TEST_build_dashboard_chachin.py - rebuild the ChaChin dashboard from the workbook.

    python TEST_build_dashboard_chachin.py TEST_ChaChin_v2.xlsx TEST_dashboard_template_chachin.html TEST_ChaChin_index.html

Reads only the typed tables (Lines, Invoices, Payments, Sales, Repayments, Calendar, Vendors, Watch) and the two typed
cells Owed!B2 / B3, so it does not matter whether Excel has recalculated. Needs: pip install openpyxl
"""
import sys, json
from datetime import datetime, date, timedelta
from decimal import Decimal, ROUND_HALF_UP
import openpyxl

ME = "ChaChin"
CATS = ["Food", "Bar", "Supply", "Cleaning", "Family Meal"]
SUBS = ["Cocktails & liquor", "Beer", "Wine", "Non-alcoholic"]
SALES = ["Food", "Cocktails & liquor", "Beer", "Wine", "Non-alcoholic"]
MONTH_NAMES = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October",
               "November", "December"]


def r2(x):  # round half up, like Excel
    return float(Decimal(repr(round(x, 6))).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def d_(v):
    if isinstance(v, datetime):
        return v.date()
    return v if isinstance(v, date) else None


def rows(ws, first=2, ncol=None):
    for row in ws.iter_rows(min_row=first, max_col=ncol, values_only=True):
        if any(v not in (None, "") for v in row):
            yield row


def main(xlsx, template, out):
    wb = openpyxl.load_workbook(xlsx)  # formulas as text: only typed cells are used
    as_of = d_(wb["Owed"]["B2"].value)
    pay_key = str(wb["Owed"]["B3"].value)

    cal = [dict(id=r[0], start=d_(r[1]), end=d_(r[2]), month=r[3], key=r[4]) for r in rows(wb["Calendar"], 2, 5) if r[0]]
    months = [(r[8], r[9]) for r in wb["Calendar"].iter_rows(min_row=2, max_col=10, values_only=True) if r[8]]

    def week_of(dt):
        for w in cal:
            if w["start"] <= dt <= w["end"]:
                return w["id"]
        return None

    # lines -> product by invoice / week / category (only lines charged to Cha Chin count as purchases)
    prod, cat_w, sub_w, ven_w = {}, {}, {}, {}
    for r in rows(wb["Lines"], 2, 18):
        dt, vendor, num, cat, sub = d_(r[1]), r[4], r[5], r[7], r[8]
        ext = r2((r[10] or 0) * (r[12] or 0))
        if (r[17] or ME) != ME:
            continue
        wk = week_of(dt)
        prod[(vendor, num)] = r2(prod.get((vendor, num), 0) + ext)
        cat_w[(wk, cat)] = cat_w.get((wk, cat), 0) + ext
        if cat == "Bar":
            sub_w[(wk, sub)] = sub_w.get((wk, sub), 0) + ext
        ven_w[(wk, vendor)] = ven_w.get((wk, vendor), 0) + ext

    pays = {}
    for r in rows(wb["Payments"], 2, 8):
        if r[3] not in (None, ""):
            pays.setdefault((r[2], r[3]), []).append(dict(date=d_(r[1]), amount=r[4] or 0, method=r[5] or "",
                                                          evidence=r[6] or "", month=r[7]))

    invoices, inv_count, fees_w = [], {}, {}
    for r in rows(wb["Invoices"], 2, 14):
        paid_by, vendor, num, dt = r[0] or ME, r[1], r[2], d_(r[3])
        fees, tax, total, terms, due = r[7] or 0, r[8] or 0, r[10] or 0, r[12] or "", d_(r[13])
        wk = week_of(dt)
        ps = pays.get((vendor, num), [])
        paid_amt = r2(sum(p["amount"] for p in ps))
        status, paid_on, paid_month, method, credit = "open", None, "", "", False
        if paid_by != ME:
            status = "other"
        elif ps and abs(paid_amt - total) < 0.005:
            status = "paid"
            dates = [p["date"] for p in ps if p["date"]]
            paid_on = max(dates).isoformat() if dates else None
            paid_month = ps[0]["month"] or (paid_on[:7] if paid_on else "")
            method = ps[-1]["method"]
            credit = method == "Credit on account"
        note = " | ".join([terms] + [p["evidence"] for p in ps if p["evidence"]])
        if status == "open" and ps:
            note += " | PARTIAL: %.2f paid so far" % paid_amt
        invoices.append(dict(vendor=vendor, number=str(num), date=dt.isoformat(), week=wk,
                             product=prod.get((vendor, num), 0.0), fees=r2(fees + tax), total=r2(total), status=status,
                             paidOn=paid_on, paidMonth=str(paid_month or ""), credit=credit,
                             due=due.isoformat() if due else None, note=note, method=method, paidBy=paid_by))
        inv_count[wk] = inv_count.get(wk, 0) + 1
        fees_w[wk] = fees_w.get(wk, 0) + fees + tax

    # weeks shown: drop future weeks (start after the position date) that have no invoices yet
    shown = [w for w in cal if inv_count.get(w["id"]) or w["start"] <= as_of]
    mmdd = lambda x: x.strftime("%m/%d")
    weeks = [dict(id=w["id"], start=mmdd(w["start"]), end=mmdd(w["end"]), month=w["month"],
                  entered=bool(inv_count.get(w["id"])), invoices=inv_count.get(w["id"], 0)) for w in shown]
    ids = [w["id"] for w in shown]
    partial = [w["id"] for w in shown if w["end"] > as_of and inv_count.get(w["id"])]
    partial_note = {w: "week still in progress on " + as_of.strftime("%m/%d") for w in partial}

    sales, venue = {}, {}
    for r in rows(wb["Sales"], 2, 5):
        if r[1]:
            sales[(r[1], r[3])] = sales.get((r[1], r[3]), 0) + (r[4] or 0)
            venue[(r[1], r[2])] = venue.get((r[1], r[2]), 0) + (r[4] or 0)

    vendors = [r[0] for r in rows(wb["Vendors"], 2, 1)]
    vend = [dict(name=v, weeks=[r2(ven_w.get((w, v), 0)) for w in ids]) for v in vendors]
    vend.sort(key=lambda v: -sum(v["weeks"]))

    watch = []
    for r in rows(wb["Watch"], 2, 6):
        if str(r[5] or "").strip().lower() in ("closed", "confirmed"):
            continue
        title = str(r[2] or "") + (" · $" + format(r[4], ",.2f") if isinstance(r[4], (int, float)) else "")
        watch.append(dict(tag=r[1], title=title, body=r[3] or ""))

    mlist = []
    for label, key in months:
        ws_ = [w for w in cal if w["key"] == key]
        if ws_:
            mlist.append(dict(key=key, label=label, short=label[:3], start=mmdd(ws_[0]["start"]), end=mmdd(ws_[-1]["end"]),
                              startIso=ws_[0]["start"].isoformat(), endIso=ws_[-1]["end"].isoformat()))
    y, m = int(pay_key[:4]), int(pay_key[5:7])
    ny, nm = (y + 1, 1) if m == 12 else (y, m + 1)
    pay_month = dict(key=pay_key, label=MONTH_NAMES[m - 1], nextKey="%04d-%02d" % (ny, nm), nextLabel=MONTH_NAMES[nm - 1])

    repaid = {}
    for r in rows(wb["Repayments"], 5, 3):
        if r[0]:
            repaid[r[0]] = repaid.get(r[0], 0) + (r[2] or 0)
    owed_to = []
    for who in sorted({i["paidBy"] for i in invoices if i["paidBy"] != ME} | set(repaid)):
        b = [i for i in invoices if i["paidBy"] == who]
        bought = r2(sum(i["total"] for i in b))
        owed_to.append(dict(name=who, bought=bought, count=len(b), repaid=r2(repaid.get(who, 0)),
                            balance=r2(bought - repaid.get(who, 0))))

    data = dict(
        asOf=as_of.isoformat(), weeks=weeks,
        categories={c: [r2(cat_w.get((w, c), 0)) for w in ids] for c in CATS},
        barSub={s: [r2(sub_w.get((w, s), 0)) for w in ids] for s in SUBS},
        fees=[r2(fees_w.get(w, 0)) for w in ids], vendors=vend, partial=partial, partialNote=partial_note,
        sales={c: [r2(sales.get((w, c), 0)) for w in ids] for c in SALES},
        venueSales={ME: [r2(venue.get((w, ME), 0)) for w in ids]},
        invoices=invoices, watch=watch, months=mlist, payMonth=pay_month, owedTo=owed_to,
        footNote="Built from %s (TEST design). Weeks run Monday to Sunday by invoice date; a week that crosses a month end "
                 "belongs to the month with more of its days. Invoices bought on another restaurant's vendor account count in "
                 "ChaChin's purchases but are owed to that restaurant, not to the vendor. \"Paid in %s\" follows the Account "
                 "month typed on the Payments sheet when the owner decided a payment counts in another month. No sales are "
                 "loaded until the restaurant opens, so ratios are blank." % (xlsx.replace("\\", "/").split("/")[-1], pay_month["label"]))

    tpl = open(template, encoding="utf-8").read()
    assert tpl.count("/*__DATA__*/") == 1, "template marker missing"
    block = ("// Generated by TEST_build_dashboard_chachin.py from %s - do not edit by hand.\nwindow.CHACHIN_DATA = %s;"
             % (xlsx.replace("\\", "/").split("/")[-1], json.dumps(data, ensure_ascii=False).replace("</", "<\\/")))
    open(out, "w", encoding="utf-8").write(tpl.replace("/*__DATA__*/", block))
    op = [i for i in invoices if i["status"] == "open"]
    print("weeks %d | invoices %d | owed to vendors %.2f (%d) | owed to restaurants %s | watch %d"
          % (len(weeks), len(invoices), sum(i["total"] for i in op), len(op),
             {o["name"]: o["balance"] for o in owed_to}, len(watch)))


if __name__ == "__main__":
    if len(sys.argv) != 4:
        sys.exit(__doc__)
    main(*sys.argv[1:])
