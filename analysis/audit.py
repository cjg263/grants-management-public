#!/usr/bin/env python3
"""
Audit the lab's own spending record against the administration's.

The lab's order log says what was *asked for*. The expense-detail statement from the
department's admin staff says what the university *actually charged* to the fund. This
compares the two and, more importantly, explains the difference: every dollar of the gap
is assigned to a named cause, so the bottom line is not "you are $25k out" but "$135k of
it predates your log, $9k is charged but unlogged, $3k you logged has not landed yet".

  python3 analysis/audit.py                    # every fund with a statement
  python3 analysis/audit.py --fund <code>      # one fund, with the line detail
  python3 analysis/audit.py --json out.json

Nothing here writes to the database, and no figure produced here feeds a balance or a
projection - the two ledgers are deliberately kept apart so a disagreement stays visible.
"""
import argparse, itertools, json, os, re, sqlite3, sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
# term boundaries and the fiscal-year start come from etl/calendar.json, never from here
sys.path.insert(0, os.path.join(ROOT, "etl"))
import spans as SPAN
DB = os.environ.get("GM_DB") or os.path.join(
    os.environ.get("GM_STATE") or os.path.expanduser(
        "~/Library/Application Support/GrantsManagement"), "grants.db")
CFG = os.path.join(ROOT, "etl", "audit.json")

# Corporate decoration that carries no information about which company this is.
# 'scientific' and 'laboratories' are deliberately NOT here: they distinguish
# real vendors from each other.
VENDOR_NOISE = {"inc", "llc", "ltd", "lp", "co", "corp", "corporation", "company",
                "incorporated", "usa", "us", "international", "global", "resources",
                "funding", "the", "of", "and"}
DEFAULTS = {"days": 75, "loose_days": 150, "tolerance": 0.02, "group_days": 45}


def load_cfg(path=CFG):
    return json.load(open(path)) if os.path.exists(path) else {}


def norm_vendor(name):
    """A vendor name reduced to its distinctive words."""
    s = re.sub(r"[^a-z0-9 ]+", " ", str(name or "").lower())
    return [w for w in s.split() if w and w not in VENDOR_NOISE]


class VendorIndex:
    """Maps the finance system's supplier names and the lab's vendor names onto a
    common key, so 'New England Biolabs Inc' and 'NEB' are one company."""

    def __init__(self, aliases):
        self.exact = {}
        for canon, variants in (aliases or {}).items():
            if canon.startswith("_"):
                continue
            self.exact[" ".join(norm_vendor(canon))] = canon
            for v in variants:
                self.exact[" ".join(norm_vendor(v))] = canon

    def key(self, name):
        words = norm_vendor(name)
        if not words:
            return None
        joined = " ".join(words)
        if joined in self.exact:
            return self.exact[joined]
        # an alias may be a prefix of a longer official name, or the reverse
        for k, canon in self.exact.items():
            if k and (joined.startswith(k + " ") or k.startswith(joined + " ")):
                return canon
        return joined

    def same(self, a, b):
        ka, kb = self.key(a), self.key(b)
        if not ka or not kb:
            return False
        if ka == kb:
            return True
        # fall back to a shared distinctive first word ('rainin' vs 'rainin llc')
        wa, wb = norm_vendor(ka), norm_vendor(kb)
        return bool(wa and wb and wa[0] == wb[0])


# Words that say nothing about which piece of kit this is.
DESC_NOISE = {"with", "without", "and", "the", "for", "set", "kit", "system", "systems",
              "unit", "new", "each", "case", "pack", "box", "bundle", "assembly", "accessories",
              "lab", "laboratory", "labor", "inst", "instrument", "univ", "size", "type",
              "model", "series", "starter", "plate", "shaker", "cycler", "thermal", "usa",
              # generic modifiers: rare enough to look distinctive, and never a product
              "duty", "heavy", "medium", "light", "standard", "deluxe", "premium", "value",
              "large", "small", "clear", "white", "black", "blue", "green", "grey", "gray"}


def desc_tokens(text):
    """The parts of an item description that identify the product - model numbers above
    all. '5920R S-4-UNIV RTR 15AND50ML' and 'Eppendorf 5920R Centrifuge' share '5920r',
    which is the whole reason they can be recognised as one purchase."""
    out = set()
    for w in re.split(r"[^a-z0-9]+", str(text or "").lower()):
        if not w or w in DESC_NOISE:
            continue
        has_digit = any(c.isdigit() for c in w)
        # a model number is short but specific; a plain word has to be longer to count
        if (has_digit and len(w) >= 3 and not w.isdigit()) or (has_digit and len(w) >= 4) \
                or (not has_digit and len(w) >= 4):
            out.add(w)
    return out


def same_product(a_text, b_text):
    return bool(desc_tokens(a_text) & desc_tokens(b_text))


def days_between(a, b):
    """Whole days between two ISO dates, or None if either is missing."""
    if not a or not b:
        return None
    import datetime as dt
    try:
        da = dt.date.fromisoformat(a[:10])
        db = dt.date.fromisoformat(b[:10])
    except ValueError:
        return None
    return abs((da - db).days)


class Audit:
    def __init__(self, db=DB, cfg=None):
        self.cx = sqlite3.connect(db)
        self.cx.row_factory = sqlite3.Row
        self.cfg = cfg if cfg is not None else load_cfg()
        m = dict(DEFAULTS)
        m.update(self.cfg.get("match") or {})
        self.m = m
        self.vendors = VendorIndex(self.cfg.get("vendor_aliases"))

    # ------------------------------------------------------------------ inputs
    def funds(self):
        """Funds that have a statement loaded."""
        return [dict(r) for r in self.cx.execute("""
            SELECT ac.project_number AS code,
                   COALESCE(g.name, ac.project_number) AS name,
                   g.id AS grant_id, g.starting_balance,
                   COUNT(*) AS n_charges,
                   ROUND(SUM(CASE WHEN ac.reclass=0 THEN ac.amount ELSE 0 END), 2) AS total,
                   MIN(ac.item_date) AS min_date, MAX(ac.item_date) AS max_date
              FROM admin_charges ac
              LEFT JOIN grants g ON g.id = ac.grant_id
             GROUP BY ac.project_number
             ORDER BY total DESC""")]

    def statements(self, code):
        return [dict(r) for r in self.cx.execute(
            "SELECT * FROM admin_files WHERE project_number=? OR project_number IS NULL "
            "ORDER BY imported_at", (code,))]

    def admin_rows(self, code):
        return [dict(r) for r in self.cx.execute("""
            SELECT ac.*, p.display_name AS person
              FROM admin_charges ac LEFT JOIN people p ON p.id = ac.person_id
             WHERE ac.project_number = ? AND ac.reclass = 0
             ORDER BY ac.item_date, ac.id""", (code,))]

    def lab_rows(self, grant_id):
        """The lab's own record of non-salary spending, as one flat list.

        Trips are exploded into their components - a statement bills airfare and lodging
        as separate charges, so a trip only ever matches piece by piece.
        """
        out = []
        for r in self.cx.execute("""
                SELECT t.id, t.order_no, t.item, t.vendor, t.total, t.date_ordered,
                       t.date_received, t.po_number, t.category, t.source, p.display_name AS person
                  FROM transactions t LEFT JOIN people p ON p.id = t.person_id
                 WHERE t.grant_id = ? AND t.ledger_role = 'canonical'
                 ORDER BY t.date_ordered, t.id""", (grant_id,)):
            d = dict(r)
            out.append({"kind": "tx", "id": d["id"], "ref": f"tx{d['id']}",
                        "label": d["item"] or f"order {d['order_no']}",
                        "order_no": d["order_no"], "vendor": d["vendor"],
                        "amount": round(float(d["total"] or 0), 2),
                        "date": d["date_ordered"], "date2": d["date_received"],
                        "category": d["category"], "source": d["source"],
                        "person": d["person"], "po": d["po_number"]})
        parts = [("airfare", "airfare"), ("ground", "ground transport"), ("lodging", "lodging"),
                 ("registration", "registration"), ("food", "meals"), ("other", "other")]
        for r in self.cx.execute("""
                SELECT tr.*, p.display_name AS person FROM travel tr
                  LEFT JOIN people p ON p.id = tr.person_id
                 WHERE tr.grant_id = ? ORDER BY tr.start_date, tr.id""", (grant_id,)):
            d = dict(r)
            for col, lab in parts:
                v = round(float(d.get(col) or 0), 2)
                if not v:
                    continue
                out.append({"kind": "travel", "id": d["id"], "ref": f"trip{d['id']}:{col}",
                            "label": f"{d['trip'] or 'trip'} — {lab}",
                            "order_no": None, "vendor": None, "amount": v,
                            "date": d["start_date"], "date2": d["end_date"],
                            "category": "Travel", "source": "Travel", "person": d["person"],
                            "po": None})
        return out

    # ------------------------------------------------------------------ matching
    def vendor_tab_rows(self):
        """The per-vendor PO tabs. The importer marks these `vendor_detail` and no total
        in the app counts them, on the understanding that the same orders are typed into
        the main order log as well. That understanding is exactly the sort of thing a
        statement can check, so unmatched charges are offered against them - not to be
        counted, but to say where the record of them actually is."""
        return [dict(r) for r in self.cx.execute(
            """SELECT id, item, vendor, total, date_ordered, source, po_number
                 FROM transactions
                WHERE ledger_role = 'vendor_detail' AND total > 0
                ORDER BY date_ordered""")]

    def trace_to_vendor_tabs(self, charges):
        """Which of these charges are recorded on a vendor tab after all."""
        rows = self.vendor_tab_rows()
        if not rows:
            return 0, 0.0
        pool = {}
        for r in rows:
            pool.setdefault(round(r["total"], 2), []).append(r)
        used, n, amt = set(), 0, 0.0
        for a in sorted(charges, key=lambda c: -c["amount"]):
            if a["amount"] <= 0:
                continue
            for c in pool.get(round(a["amount"], 2), []):
                if c["id"] in used:
                    continue
                gap = days_between(a["item_date"], c["date_ordered"])
                if gap is None or gap > self.m["loose_days"]:
                    continue
                used.add(c["id"])
                a["on_vendor_tab"] = {"source": c["source"], "item": c["item"],
                                      "date": c["date_ordered"], "gap": gap}
                n += 1
                amt += a["amount"]
                break
        return n, round(amt, 2)

    def match(self, admin, lab):
        """Pair university charges with the lab's orders.

        Greedy and best-first: an exact amount from the same vendor a few days apart is
        taken before a same-amount-different-vendor pair months apart, so a strong match
        is never consumed by a weak one. Returns (links, leftover_admin, leftover_lab).
        """
        tol, days, loose = self.m["tolerance"], self.m["days"], self.m["loose_days"]
        forced = {k: v for k, v in (self.cfg.get("links") or {}).items() if not k.startswith("_")}
        by_ref = {r["ref"]: r for r in lab}
        links, used_a, used_l = [], set(), set()

        # 1. Pairings made by hand always win, and several charges may be pinned to one
        #    row: that is how a bundle is recorded when the sum is not exact enough for
        #    the matcher to find it on its own.
        byhand = {}
        for a in admin:
            ref = forced.get(a["key"])
            if ref and ref in by_ref:
                byhand.setdefault(ref, []).append(a)
        for ref, charges in byhand.items():
            t = by_ref[ref]
            links.append({"admin": charges, "lab": [t], "score": 0,
                          "method": "paired by hand" if len(charges) == 1
                                    else f"paired by hand, {len(charges)} charges"})
            used_l.add(ref)
            for a in charges:
                used_a.add(a["key"])

        # 2. one charge to one order
        cands = []
        for a in admin:
            if a["key"] in used_a or a["amount"] == 0:
                continue
            for t in lab:
                if t["ref"] in used_l or abs(a["amount"] - t["amount"]) > tol:
                    continue
                gap = self._gap(a["item_date"], t)
                vend = self.vendors.same(a["supplier"], t["vendor"])
                if gap is None:
                    # The Equipment register carries no order date, so time is no evidence
                    # either way and the amount alone is too weak to pair on. Something else
                    # has to agree. The vendor often will not: the lab writes down who MADE
                    # the instrument, the university records who INVOICED it, so a Fisher
                    # line and an Eppendorf line are routinely the same centrifuge. The
                    # model number in the description is the reliable witness.
                    prod = same_product(a["comment"] or a["exp_type"], t["label"])
                    if not (vend or prod):
                        continue
                    cands.append((760 if prod else 800, a, t, vend, None))
                    continue
                if gap > loose or (not vend and gap > days):
                    continue
                # lower is better: vendor agreement dominates, then closeness in time
                cands.append(((0 if vend else 500) + gap, a, t, vend, gap))
        for score, a, t, vend, gap in sorted(cands, key=lambda c: (c[0], c[1]["id"], c[2]["ref"])):
            if a["key"] in used_a or t["ref"] in used_l:
                continue
            links.append({"admin": [a], "lab": [t], "score": score, "gap": gap,
                          "method": (("amount and product name, no order date" if score == 760
                                      else "vendor and amount, no order date") if gap is None else
                                     "vendor and amount" if vend else "amount and date")})
            used_a.add(a["key"])
            used_l.add(t["ref"])

        # 3. one PO in the order log, several charges on the statement. This is the
        #    normal shape of the data rather than an exception: the lab logs a purchase
        #    order, the statement itemises what was on it.
        links.extend(self._po_groups(admin, lab, used_a, used_l))
        rest_a = [a for a in admin if a["key"] not in used_a and a["amount"] > 0]
        rest_l = [t for t in lab if t["ref"] not in used_l and t["amount"] > 0]
        for group in self._groups(rest_l, rest_a, used_l, used_a, one_to="admin"):
            links.append(group)

        # 4. one line in the register that the university billed as an instrument plus
        #    its accessories, under a supplier name the register never mentions
        links.extend(self._bundles(admin, lab, used_a, used_l))

        left_a = [a for a in admin if a["key"] not in used_a]
        left_l = [t for t in lab if t["ref"] not in used_l]
        return links, left_a, left_l

    def _bundles(self, admin, lab, used_a, used_l):
        """A bundle: one row in the Equipment register, several charges on the statement.

        A sonicator is bought once and billed four times - the unit, the horn, the
        enclosure, the stand - and the register keeps the single price that was quoted.
        Vendor agreement is no use here, because the register names the maker and the
        statement names the distributor, so the group is anchored on the product instead:
        one charge must share a rare word with the register's description, and be the
        largest part of the total. Without that anchor, any five small charges that happen
        to add up would pair with anything - which is how a Qiagen vacuum pump ends up
        looking like five Azenta sequencing runs.
        """
        tol = self.m["tolerance"]
        rest_a = [a for a in admin if a["key"] not in used_a and a["amount"] > 0]
        rest_l = [t for t in lab if t["ref"] not in used_l and t["amount"] > 0]
        if not rest_a or not rest_l:
            return []
        rare = self._rare_tokens(rest_a, rest_l)
        out = []
        for t in sorted(rest_l, key=lambda r: -r["amount"]):
            if t["ref"] in used_l:
                continue
            toks = desc_tokens(t["label"]) & rare
            if not toks:
                continue
            anchors = [a for a in rest_a
                       if a["key"] not in used_a
                       and desc_tokens(a["comment"] or a["exp_type"]) & toks
                       # the instrument, not one of its accessories
                       and a["amount"] >= 0.4 * t["amount"] and a["amount"] <= t["amount"] + tol
                       and self._within(a["item_date"], t["date"], self.m["loose_days"])]
            hit = None
            for anchor in sorted(anchors, key=lambda a: -a["amount"]):
                gap = round(t["amount"] - anchor["amount"], 2)
                if abs(gap) <= tol:
                    continue                       # a plain one-to-one, not a bundle
                pool = [a for a in rest_a
                        if a["key"] not in used_a and a["key"] != anchor["key"]
                        and a["amount"] <= gap + tol
                        and self.vendors.same(a["supplier"], anchor["supplier"])
                        and self._within(a["item_date"], anchor["item_date"],
                                         self.m["group_days"])]
                pool = sorted(pool, key=lambda a: -a["amount"])[:14]
                for n in (1, 2, 3):
                    for combo in itertools.combinations(pool, n):
                        if abs(sum(c["amount"] for c in combo) - gap) <= tol:
                            hit = (anchor,) + combo
                            break
                    if hit:
                        break
                if hit:
                    break
            if not hit:
                continue
            used_l.add(t["ref"])
            for a in hit:
                used_a.add(a["key"])
            out.append({"admin": list(hit), "lab": [t], "score": 850,
                        "method": f"one purchase billed as {len(hit)} charges"})
        return out

    @staticmethod
    def _gap(admin_date, lab_row):
        """Days between a charge and an order, taking whichever of the order's dates is
        closer. None when the order carries no date at all - the Equipment tab has none."""
        gaps = [g for g in (days_between(admin_date, lab_row["date"]),
                            days_between(admin_date, lab_row.get("date2"))) if g is not None]
        return min(gaps) if gaps else None

    @staticmethod
    def _within(a, b, win):
        """Close enough in time to be the same purchase. An undated row cannot be ruled
        out on time, so it passes - the caller has already required the vendor to agree."""
        g = days_between(a, b)
        return True if g is None else g <= win

    @staticmethod
    def _subset(pool, target, maxn, tol=2):
        """Smallest set of charges adding up to the target, in whole cents.

        Depth-first with the pool sorted large-first, pruning any branch that can no
        longer reach the target. Much faster than trying every combination, and it
        returns the SMALLEST set that works - which is nearly always the right one,
        because a purchase order has a handful of lines, not a dozen.
        """
        n = len(pool)
        suffix = [0] * (n + 1)
        for i in range(n - 1, -1, -1):
            suffix[i] = suffix[i + 1] + pool[i][0]

        def walk(i, remaining, depth, picked):
            if abs(remaining) <= tol:
                return picked
            if depth == 0 or i >= n or remaining < -tol or suffix[i] < remaining - tol:
                return None
            for j in range(i, n):
                if pool[j][0] > remaining + tol:
                    continue
                got = walk(j + 1, remaining - pool[j][0], depth - 1, picked + [pool[j]])
                if got:
                    return got
                if suffix[j + 1] < remaining - tol:
                    break
            return None

        for depth in range(2, maxn + 1):
            hit = walk(0, target, depth, [])
            if hit:
                return hit
        return None

    def _po_groups(self, admin, lab, used_a, used_l):
        """Match one order-log row against the several charges that made it up.

        Confidence decides who gets what, not size. A grouping of two charges billed
        three days apart is far better evidence than one of five spread over six weeks,
        and if the loose grouping is allowed to go first it will happily swallow the
        pieces the tight one needed - a PO for 'Books' quietly absorbing a monitor
        because the arithmetic happened to work. So every candidate is built first, then
        they are taken fewest-charges-and-closest-together first.
        """
        win = self.m["group_days"]
        cand = []
        for t in lab:
            if t["ref"] in used_l or t["amount"] <= 0:
                continue
            target = round(t["amount"] * 100)
            pool = [(round(a["amount"] * 100), a) for a in admin
                    if a["key"] not in used_a and a["amount"] > 0
                    and round(a["amount"] * 100) <= target
                    and self.vendors.same(a["supplier"], t["vendor"])
                    and self._within(a["item_date"], t["date"], win)]
            if len(pool) < 2:
                continue
            pool.sort(key=lambda x: -x[0])
            hit = self._subset(pool[:20], target, 5)
            if not hit or len(hit) < 2:
                continue
            rows = [a for _, a in hit]
            shared = any(desc_tokens(a["comment"] or a["exp_type"]) & desc_tokens(t["label"])
                         for a in rows)
            gaps = [g for g in (days_between(a["item_date"], t["date"]) for a in rows)
                    if g is not None]
            if gaps:
                spread = max(gaps)
            else:
                # An undated row (the Equipment register) puts no limit on the search, so
                # arithmetic alone will always find something: five unrelated charges that
                # happen to total a lab scale. Insist the description agrees, and judge how
                # tight the grouping is by how close the CHARGES are to each other, or a
                # row with no date would rank as the most confident evidence there is.
                if not shared:
                    continue
                dates = sorted(a["item_date"] for a in rows if a["item_date"])
                spread = (days_between(dates[0], dates[-1]) or 0) if len(dates) > 1 else 0
                if spread > win:
                    continue
            cand.append((len(rows), 0 if shared else 1, spread, t["ref"], t, rows))
        out = []
        for _, _, spread, _, t, rows in sorted(cand, key=lambda c: (c[0], c[1], c[2], c[3])):
            if t["ref"] in used_l or any(a["key"] in used_a for a in rows):
                continue
            used_l.add(t["ref"])
            for a in rows:
                used_a.add(a["key"])
            out.append({"admin": rows, "lab": [t], "score": 700,
                        "method": f"one order, itemised as {len(rows)} charges"})
        return out

    def _groups(self, many, ones, used_many, used_ones, one_to):
        """Find one row on one side whose amount is the sum of 2-4 rows on the other,
        from the same vendor and close in time. This is what a split shipment looks like:
        one order, three invoices."""
        tol, win = self.m["tolerance"], self.m["group_days"]
        idkey = (lambda r: r["ref"]) if one_to == "lab" else (lambda r: r["key"])
        manykey = (lambda r: r["key"]) if one_to == "lab" else (lambda r: r["ref"])
        mdate = (lambda r: r["item_date"]) if one_to == "lab" else (lambda r: r["date"])
        odate = (lambda r: r["date"]) if one_to == "lab" else (lambda r: r["item_date"])
        mvend = (lambda r: r["supplier"]) if one_to == "lab" else (lambda r: r["vendor"])
        ovend = (lambda r: r["vendor"]) if one_to == "lab" else (lambda r: r["supplier"])
        out = []
        for o in sorted(ones, key=lambda r: -r["amount"]):
            if idkey(o) in used_ones:
                continue
            pool = [m for m in many
                    if manykey(m) not in used_many
                    and self.vendors.same(mvend(m), ovend(o))
                    and self._within(mdate(m), odate(o), win)
                    and m["amount"] <= o["amount"] + tol]
            if not (2 <= len(pool) <= 14):
                continue
            hit = None
            for n in (2, 3, 4):
                for combo in itertools.combinations(sorted(pool, key=lambda r: -r["amount"]), n):
                    if abs(sum(c["amount"] for c in combo) - o["amount"]) <= tol:
                        hit = combo
                        break
                if hit:
                    break
            if not hit:
                continue
            used_ones.add(idkey(o))
            for c in hit:
                used_many.add(manykey(c))
            out.append({"admin": list(hit) if one_to == "lab" else [o],
                        "lab": [o] if one_to == "lab" else list(hit),
                        "method": "split across several charges" if one_to == "lab"
                                  else "several orders billed together",
                        "score": 900})
        return out

    # ------------------------------------------------------------------ the report
    def report(self, code, detail=True):
        fund = next((f for f in self.funds() if f["code"] == code), None)
        if not fund:
            return {"error": f"no statement loaded for {code}"}
        admin = self.admin_rows(code)
        gid = fund["grant_id"]
        lab = self.lab_rows(gid) if gid else []

        salary = [a for a in admin if a["kind"] == "salary"]
        nonsal = [a for a in admin if a["kind"] != "salary"]

        # When the lab's log begins. Used to explain what is left over at the end, NOT to
        # decide what may be matched: the Equipment register carries no dates, and the
        # startup equipment bought before the lab opened is exactly what lives in it. A
        # charge from before the log starts can still be the undated bench centrifuge
        # sitting in that register, so everything is offered to the matcher and the
        # cutoff is applied to whatever fails to pair.
        lab_dates = [t["date"] for t in lab if t["date"]]
        log_start = min(lab_dates) if lab_dates else None

        links, left_a, left_l = self.match(nonsal, lab)
        cats = self._categories(nonsal, lab)

        s = lambda rows: round(sum(r["amount"] for r in rows), 2)
        admin_ns, lab_ns = s(nonsal), s(lab)
        drift = round(sum(s(l["admin"]) - s(l["lab"]) for l in links), 2)
        zero_a = [a for a in left_a if a["amount"] == 0]
        early = lambda a: bool(log_start and a["item_date"] and a["item_date"] < log_start)
        pre = [a for a in left_a if a["amount"] != 0 and early(a)]
        unlogged = [a for a in left_a if a["amount"] != 0 and not early(a)]
        unposted = [t for t in left_l if t["amount"] != 0]
        # pre-log charges are offered for pairing as well: the startup equipment they
        # describe is exactly what sits undated in the Equipment register
        # before anything else: is a charge with no main-log entry sitting on a vendor tab?
        vt_n, vt_amt = self.trace_to_vendor_tabs(pre + unlogged)

        suggest = self._suggest(pre + unlogged, unposted)

        # Every dollar between the two totals lands in exactly one of these.
        buckets = [
            {"key": "pre", "label": "charged before your order log starts, and unmatched",
             "amount": s(pre), "n": len(pre), "sign": 1,
             "why": f"the statement opens {fund['min_date']}, your first logged order is {log_start}"
                    f" — anything here that is in the Equipment register has already been paired off"
                    if log_start else "no dated orders in the lab's log"},
            {"key": "unlogged", "label": "charged to the fund, not in your log",
             "amount": s(unlogged), "n": len(unlogged), "sign": 1,
             "why": "money the university has taken that your order log has no record of"
                    + (f" — ${vt_amt:,.0f} of it is on a per-vendor tab, which the app "
                       f"excludes from every total" if vt_amt else "")},
            {"key": "unposted", "label": "in your log, not yet charged",
             "amount": -s(unposted), "n": len(unposted), "sign": -1,
             "why": "ordered but not billed yet, or never billed"},
            {"key": "drift", "label": "matched, but for a different amount",
             "amount": drift, "n": sum(1 for l in links if abs(s(l["admin"]) - s(l["lab"])) > 0.005),
             "sign": 1, "why": "shipping, tax or a price change after the order went in"},
        ]
        checksum = round(admin_ns - lab_ns - sum(b["amount"] for b in buckets), 2)

        app_spent = lab_ns + sum(
            r["amt"] for r in self.cx.execute(
                """SELECT COALESCE(SUM(salary_fringe),0) AS amt FROM effort
                    WHERE grant_id = ? AND """
                + SPAN.sql_term_date("end") + """ <= date('now')""", (gid,))) if gid else lab_ns
        rep = {
            "fund": fund,
            "statements": [dict(r) for r in self.cx.execute(
                "SELECT filename, imported_at, row_count, total, min_date, max_date "
                "FROM admin_files WHERE project_number=?", (code,))],
            "log_start": log_start,
            "nonsalary": {
                "admin": admin_ns, "lab": lab_ns,
                "difference": round(admin_ns - lab_ns, 2),
                "buckets": buckets,
                "checksum": checksum,
                "matched_n": len(links),
                "matched_admin": round(sum(s(l["admin"]) for l in links), 2),
                "matched_lab": round(sum(s(l["lab"]) for l in links), 2),
                "zero_rows": len(zero_a),
                "prelog_n": len(pre),
                "on_vendor_tab_n": vt_n,
                "on_vendor_tab_amount": vt_amt,
                "suggestions_n": len(suggest),
                "suggestions_amount": round(sum(x["amount"] for x in suggest), 2),
            },
            "salary": self._salary(code, gid, salary),
            "balance": self._balance(code, admin_ns + s(salary), s(salary), app_spent),
            "categories": cats,
            "kinds": self._kind_breakdown(links, pre, unlogged, unposted),
            "decisions": {k: v for k, v in (self.cfg.get("decisions") or {}).items()
                          if not k.startswith("_")},
        }
        if detail:
            rep["unlogged"] = sorted(unlogged, key=lambda a: -abs(a["amount"]))
            rep["prelog"] = sorted(pre, key=lambda a: -abs(a["amount"]))
            rep["unposted"] = sorted(unposted, key=lambda t: -abs(t["amount"]))
            rep["drift"] = sorted(
                [{"admin": l["admin"], "lab": l["lab"], "method": l["method"],
                  "delta": round(s(l["admin"]) - s(l["lab"]), 2)}
                 for l in links if abs(s(l["admin"]) - s(l["lab"])) > 0.005],
                key=lambda d: -abs(d["delta"]))
            rep["suggestions"] = suggest
            rep["matches"] = [
                {"admin": l["admin"], "lab": l["lab"], "method": l["method"],
                 "delta": round(s(l["admin"]) - s(l["lab"]), 2)} for l in links]
        return rep

    def _suggest(self, unlogged, unposted):
        """The same amount left over on both sides is almost always one charge the
        matcher would not commit to - a different vendor name, or no date to go on.
        Offered for confirmation rather than assumed: guessing here would quietly
        hide real unlogged spending."""
        tol, loose = self.m["tolerance"], self.m["loose_days"]
        # Travel is booked months before it is billed, so it gets a longer leash than a
        # reagent order does. Past that, two equal amounts are just a coincidence.
        travel_days = self.m.get("travel_days", 365)
        pool = {}
        for t in unposted:
            pool.setdefault(round(t["amount"], 2), []).append(t)
        out, taken = [], set()
        for a in sorted(unlogged, key=lambda r: -abs(r["amount"])):
            for delta in (0.0, tol, -tol):
                for t in pool.get(round(a["amount"] + delta, 2), []):
                    if t["ref"] in taken:
                        continue
                    gap = self._gap(a["item_date"], t)
                    limit = travel_days if "Travel" in (a["category"], t["category"]) else loose
                    if gap is not None and gap > limit:
                        continue
                    # An equal amount on its own is a coincidence as often as a match.
                    # Ask for one more thing to agree: the vendor, or the category, or
                    # an absent date that makes the timing no evidence either way.
                    if not (gap is None
                            or self.vendors.same(a["supplier"], t["vendor"])
                            or a["category"] == t["category"]):
                        continue
                    taken.add(t["ref"])
                    out.append({"amount": a["amount"], "admin": a, "lab": t, "gap": gap,
                                "why": "no order date to check against" if gap is None else
                                       "same amount, different vendor name"
                                       if self.vendors.key(a["supplier"]) != self.vendors.key(t["vendor"])
                                       else "same amount, dates apart"})
                    break
                else:
                    continue
                break
        out.extend(self._suggest_by_name(unlogged, unposted, taken,
                                         {x["admin"]["key"] for x in out}))
        return sorted(out, key=lambda d: -abs(d["amount"]))

    @staticmethod
    def _rare_tokens(unlogged, unposted):
        """Which description words actually identify a product.

        'block' turns up on a dozen unrelated lines and pairs none of them; 'geldoc'
        turns up twice and pairs exactly the right two. Rather than keep a list of
        words to distrust, count them: a token that is everywhere carries no
        information, and one that is almost nowhere carries a lot."""
        df = {}
        for r in unlogged:
            for w in desc_tokens(r["comment"] or r["exp_type"]):
                df[w] = df.get(w, 0) + 1
        for r in unposted:
            for w in desc_tokens(r["label"]):
                df[w] = df.get(w, 0) + 1
        cap = max(4, int(0.02 * (len(unlogged) + len(unposted))))
        return {w for w, n in df.items() if n <= cap}

    def _suggest_by_name(self, unlogged, unposted, taken, taken_a):
        """The same instrument at two different prices.

        Capital kit is where the lab's record and the university's most often disagree on
        the figure: the register keeps the quoted or list price, the invoice lands at
        another. The amounts therefore cannot be used to find the pair - only the product
        name can. Restricted to undated rows, which in practice means the Equipment
        register, and never applied automatically: a price difference is a finding, and
        confirming it is the point rather than something to be assumed away."""
        out = []
        rare = self._rare_tokens(unlogged, unposted)
        for a in sorted(unlogged, key=lambda r: -abs(r["amount"])):
            if a["key"] in taken_a or a["amount"] <= 0:
                continue
            best = None
            for t in unposted:
                if t["ref"] in taken or t["date"] or t["amount"] <= 0:
                    continue
                shared = (desc_tokens(a["comment"] or a["exp_type"])
                          & desc_tokens(t["label"]) & rare)
                if not shared:
                    continue
                # a part is not its instrument: keep the two prices within sight of each other
                lo, hi = sorted((a["amount"], t["amount"]))
                if lo / hi < 0.5:
                    continue
                score = (-len(shared), abs(a["amount"] - t["amount"]))
                if best is None or score < best[0]:
                    best = (score, t, shared)
            if not best:
                continue
            _, t, shared = best
            taken.add(t["ref"])
            taken_a.add(a["key"])
            out.append({"amount": a["amount"], "admin": a, "lab": t, "gap": None,
                        "delta": round(a["amount"] - t["amount"], 2),
                        "why": f"same product ({', '.join(sorted(shared)[:2])}), "
                               f"different price"})
        return out

    def _wage_check(self, code):
        """Is the uplift hidden inside the wage lines?

        The worrying possibility is not that fringe and tuition are absent from the
        statement, but that they are being charged and simply not named - folded into the
        salary figure so the fund is billed for them invisibly. That is testable. Payroll
        pays a known rate a known number of times a year, so a cheque can be compared with
        the base rate for the fiscal year it falls in. A cheque carrying 25.3% fringe sits
        at 1.25 times base; one carrying 38.5% grad tuition at 1.39. A cheque that is
        exactly base is exactly base.

        Ratios BELOW one mean something quite different and harmless: the person's pay is
        split across funds and this one carries a share.
        """
        rows, worst = [], 0.0
        people = self.cx.execute("""SELECT DISTINCT p.id, p.display_name FROM people p
             JOIN admin_charges a ON a.person_id = p.id
            WHERE a.kind='salary' AND a.project_number=? ORDER BY p.display_name""",
            (code,)).fetchall()
        for p in people:
            cheques = [dict(r) for r in self.cx.execute(
                """SELECT item_date, amount FROM admin_charges
                    WHERE person_id=? AND kind='salary' AND amount>0 AND project_number=?
                    ORDER BY item_date""", (p["id"], code))]
            dates = sorted({c["item_date"] for c in cheques if c["item_date"]})
            gaps = [g for g in (days_between(a, b) for a, b in zip(dates, dates[1:]))
                    if g is not None]
            if not gaps:
                continue
            gaps.sort()
            per_year = 26 if gaps[len(gaps) // 2] <= 14 else 24
            byfy = {}
            for c in cheques:
                if not c["item_date"]:
                    continue
                byfy.setdefault(SPAN.fy_of(c["item_date"]), []).append(round(c["amount"], 2))
            for fyr, amts in sorted(byfy.items()):
                if len(amts) < 3:
                    continue
                mode = max(set(amts), key=amts.count)
                cost = self.cx.execute(
                    "SELECT base_salary FROM v_person_cost WHERE person_id=? AND fiscal_year=?",
                    (p["id"], fyr)).fetchone()
                if not cost or not cost["base_salary"]:
                    continue
                expected = cost["base_salary"] / per_year
                ratio = mode / expected if expected else 0
                worst = max(worst, ratio)
                rows.append({"person": p["display_name"], "fiscal_year": fyr,
                             "cheques": len(amts), "cheque": mode,
                             "base_per_period": round(expected, 2),
                             "ratio": round(ratio, 3), "per_year": per_year,
                             "reading": "exactly base pay" if abs(ratio - 1) < 0.02 else
                                        "carries an uplift" if ratio > 1.15 else
                                        "a share of their pay" if ratio < 0.9 else
                                        "near base pay"})
        verdict = ("no rows to test" if not rows else
                   "uplift is inside the wage lines" if worst > 1.15 else
                   "wage lines are base pay only")
        return {"verdict": verdict, "worst_ratio": round(worst, 3), "rows": rows}

    def _balance(self, code, admin_total, wages, app_spent):
        """Reconcile against the fund balance report, which is the control total.

        An expense-detail file lists what was charged. It cannot prove nothing else was:
        an account line left out of the extract looks exactly like a cost the fund never
        bore. The balance report closes that hole, because the university's own 'actuals'
        figure has to account for every dollar it has taken. Whatever that exceeds the
        itemised detail by is being charged without being shown.
        """
        b = (self.cfg.get("balances") or {}).get(code)
        if not b:
            return None
        actuals = float(b.get("actuals") or 0)
        budget = float(b.get("budget") or 0)
        nlc = float(b.get("non_labor_commitments") or 0)
        lc = float(b.get("labor_commitments") or 0)
        stated = b.get("available")
        derived = round(budget - actuals - nlc - lc, 2)
        pending = float(b.get("pending_budget") or 0)
        unitemised = round(actuals - admin_total, 2)
        return {
            "as_of": b.get("as_of"), "note": b.get("note"),
            "budget": budget, "actuals": actuals,
            "non_labor_commitments": nlc, "labor_commitments": lc,
            "commitments": round(nlc + lc, 2),
            "available": float(stated) if stated is not None else derived,
            "available_derived": derived,
            "adds_up": stated is None or abs(float(stated) - derived) < 0.02,
            "pending_budget": pending,
            "available_with_pending": round((float(stated) if stated is not None
                                             else derived) + pending, 2),
            "budget_with_pending": round(budget + pending, 2),
            # the whole point: what their books charge that the detail never shows
            "itemised": round(admin_total, 2),
            "unitemised": unitemised,
            "unitemised_pct": round(unitemised / actuals * 100, 2) if actuals else 0,
            "implied_rate_on_wages": round(unitemised / wages * 100, 2) if wages else None,
            "app_spent": round(app_spent, 2),
            "app_vs_actuals": round(app_spent - actuals, 2),
        }

    def _salary(self, code, gid, salary):
        """Salary is not in the order log at all - the lab tracks it as commitments in
        `effort`. So it is compared in aggregate, per person, actual against planned.

        The two sides must be made comparable first. The lab's commitment is a person's
        FULL cost - stipend plus fringe, plus tuition remission for a graduate student -
        while a statement may carry only the wage line, with fringe and tuition charged
        somewhere the export never sees. Holding one against the other reads as a huge
        underspend that is really just two different definitions of 'salary'. So when the
        statement shows no fringe or tuition account line at all, the comparison is made
        against base pay, and the uplift is reported separately.
        """
        has_fringe = bool(self.cx.execute(
            """SELECT 1 FROM admin_charges WHERE project_number=? AND reclass=0
                 AND (exp_type LIKE '%ringe%' OR exp_type LIKE '%FRB%'
                      OR exp_type LIKE '%uition%' OR exp_type LIKE '%enefit%'
                      OR exp_type LIKE '%TUI%') LIMIT 1""", (code,)).fetchone())
        # What fraction of a person's cost is fringe/tuition rather than pay. Taken for the
        # fiscal year of the term being compared, not the person's latest: the switches can
        # differ between years, and using the wrong year's shows up as a fake shortfall.
        uplift, latest = {}, {}
        for r in self.cx.execute("""SELECT person_id, fiscal_year, base_salary, annual_cost,
                                           fringe_amount, tuition_amount
                                      FROM v_person_cost ORDER BY person_id, fiscal_year"""):
            if r["annual_cost"]:
                share = (r["base_salary"] / r["annual_cost"],
                         r["fringe_amount"] / r["annual_cost"],
                         r["tuition_amount"] / r["annual_cost"])
                uplift[(r["person_id"], r["fiscal_year"])] = share
                latest[r["person_id"]] = share
        by_person = {}
        for a in salary:
            k = a["person"] or a["employee_raw"] or "unattributed"
            d = by_person.setdefault(k, {"person": k, "admin": 0.0, "n": 0, "lab": 0.0,
                                         "first": a["item_date"], "last": a["item_date"]})
            d["admin"] += a["amount"]
            d["n"] += 1
            d["first"] = min(d["first"] or a["item_date"], a["item_date"] or "")
            d["last"] = max(d["last"] or "", a["item_date"] or "")
        last = max((a["item_date"] for a in salary if a["item_date"]), default=None)
        if gid and last:
            # Only terms that had ENDED by the last charge on the statement. A term still
            # running is committed in full but billed only as far as it has run, so
            # including it would read as a shortfall that is really just the calendar.
            for r in self.cx.execute("""
                    SELECT p.display_name AS person, p.id AS pid, e.salary_fringe AS amt,
                           """ + SPAN.sql_term_fy("e.cal_year", "e.semester") + """ AS fy
                      FROM effort e JOIN people p ON p.id = e.person_id
                     WHERE e.grant_id = ? AND e.salary_fringe > 0
                       AND """ + SPAN.sql_term_date("end", "e.cal_year", "e.semester") + """ <= ?""",
                    (gid, last)):
                d = by_person.setdefault(r["person"], {"person": r["person"], "admin": 0.0,
                                                       "n": 0, "lab": 0.0, "first": None,
                                                       "last": None})
                pay, fr, tu = uplift.get((r["pid"], r["fy"]),
                                          latest.get(r["pid"], (1.0, 0.0, 0.0)))
                d["lab"] += r["amt"]
                d["lab_pay"] = d.get("lab_pay", 0.0) + r["amt"] * pay
                d["lab_fringe"] = d.get("lab_fringe", 0.0) + r["amt"] * fr
                d["lab_tuition"] = d.get("lab_tuition", 0.0) + r["amt"] * tu
        for d in by_person.values():
            d["admin"] = round(d["admin"], 2)
            d["lab"] = round(d["lab"], 2)
            # the part of the commitment that is pay rather than fringe/tuition
            d["lab_pay"] = round(d.get("lab_pay", 0.0), 2)
            d["lab_fringe"] = round(d.get("lab_fringe", 0.0), 2)
            d["lab_tuition"] = round(d.get("lab_tuition", 0.0), 2)
            d["lab_uplift"] = round(d["lab"] - d["lab_pay"], 2)
            d["compare_to"] = d["lab"] if has_fringe else d["lab_pay"]
            d["delta"] = round(d["admin"] - d["compare_to"], 2)
        open_term = 0.0
        if gid and last:
            open_term = self.cx.execute("""
                SELECT COALESCE(SUM(e.salary_fringe),0) FROM effort e
                 WHERE e.grant_id = ?
                   AND """ + SPAN.sql_term_date("start", "e.cal_year", "e.semester") + """ <= ?
                   AND """ + SPAN.sql_term_date("end", "e.cal_year", "e.semester") + """ > ?""",
                (gid, last, last)).fetchone()[0]
        whole = {"committed": 0.0, "pay": 0.0, "fringe": 0.0, "tuition": 0.0}
        if gid:
            for r in self.cx.execute("""
                    SELECT e.person_id AS pid, e.salary_fringe AS amt,
                           """ + SPAN.sql_term_fy("e.cal_year", "e.semester") + """ AS fy
                      FROM effort e WHERE e.grant_id = ? AND e.salary_fringe > 0""", (gid,)):
                pay, fr, tu = uplift.get((r["pid"], r["fy"]),
                                         latest.get(r["pid"], (1.0, 0.0, 0.0)))
                whole["committed"] += r["amt"]
                whole["pay"] += r["amt"] * pay
                whole["fringe"] += r["amt"] * fr
                whole["tuition"] += r["amt"] * tu
            for k in whole:
                whole[k] = round(whole[k], 2)
            whole["never_charged"] = round(whole["fringe"] + whole["tuition"], 2)

        rows = sorted(by_person.values(), key=lambda d: -d["admin"])
        return {"through": last, "open_term": round(open_term, 2), "whole_fund": whole,
                "wage_check": self._wage_check(code),
                "has_fringe": has_fringe,
                "admin": round(sum(d["admin"] for d in rows), 2),
                "lab": round(sum(d["lab"] for d in rows), 2),
                "lab_pay": round(sum(d["lab_pay"] for d in rows), 2),
                "lab_fringe": round(sum(d["lab_fringe"] for d in rows), 2),
                "lab_tuition": round(sum(d["lab_tuition"] for d in rows), 2),
                "lab_uplift": round(sum(d["lab_uplift"] for d in rows), 2),
                "compare_to": round(sum(d["compare_to"] for d in rows), 2),
                "by_person": rows}

    def _kind_breakdown(self, links, pre, unlogged, unposted):
        """The same reconciliation as the headline, but per kind of cost.

        A matched pair is filed under what the LAB calls it, not the university: their
        chart of accounts puts a bench centrifuge under laboratory supplies, so their own
        label cannot answer 'how far out is my supplies spending'. Unmatched rows have
        only one side to go on, so they use whichever label exists.
        """
        kind_of = {r["name"]: r["kind"] for r in
                   (dict(x) for x in self.cx.execute("SELECT name, kind FROM categories"))}
        K = lambda c: kind_of.get(c, "other")
        out = {}
        def slot(k):
            return out.setdefault(k, {"kind": k, "admin": 0.0, "lab": 0.0, "matched": 0,
                                      "matched_admin": 0.0, "matched_lab": 0.0,
                                      "unlogged": 0.0, "unlogged_n": 0,
                                      "on_vendor_tab": 0.0, "on_vendor_tab_n": 0,
                                      "prelog": 0.0, "prelog_n": 0,
                                      "unposted": 0.0, "unposted_n": 0})
        for m in links:
            d = slot(K(m["lab"][0]["category"]))
            a = sum(x["amount"] for x in m["admin"])
            l = sum(x["amount"] for x in m["lab"])
            d["admin"] += a
            d["lab"] += l
            d["matched_admin"] += a
            d["matched_lab"] += l
            d["matched"] += 1
        for a in pre:
            d = slot(K(a["category"]))
            d["admin"] += a["amount"]
            d["prelog"] += a["amount"]
            d["prelog_n"] += 1
            if a.get("on_vendor_tab"):
                d["on_vendor_tab"] += a["amount"]
                d["on_vendor_tab_n"] += 1
        for a in unlogged:
            d = slot(K(a["category"]))
            d["admin"] += a["amount"]
            d["unlogged"] += a["amount"]
            d["unlogged_n"] += 1
            if a.get("on_vendor_tab"):
                d["on_vendor_tab"] += a["amount"]
                d["on_vendor_tab_n"] += 1
        for t in unposted:
            d = slot(K(t["category"]))
            d["lab"] += t["amount"]
            d["unposted"] += t["amount"]
            d["unposted_n"] += 1
        for d in out.values():
            for f in ("admin", "lab", "matched_admin", "matched_lab", "unlogged",
                      "on_vendor_tab", "prelog", "unposted"):
                d[f] = round(d[f], 2)
            d["delta"] = round(d["admin"] - d["lab"], 2)
            d["drift"] = round(d["matched_admin"] - d["matched_lab"], 2)
        return sorted(out.values(), key=lambda d: -(abs(d["admin"]) + abs(d["lab"])))

    def _kinds(self, cats):
        """The university's chart of accounts is coarser than the lab's - everything from
        primers to a bench centrifuge can land in 'ODC: Supplies Laboratory'. Rolling both
        sides up to the kind of cost makes the comparison mean something."""
        kind_of = {r["name"]: r["kind"] for r in
                   (dict(x) for x in self.cx.execute("SELECT name, kind FROM categories"))}
        out = {}
        for c in cats:
            k = kind_of.get(c["category"], "other")
            d = out.setdefault(k, {"kind": k, "admin": 0.0, "lab": 0.0})
            d["admin"] += c["admin"]
            d["lab"] += c["lab"]
        for d in out.values():
            d["admin"] = round(d["admin"], 2)
            d["lab"] = round(d["lab"], 2)
            d["delta"] = round(d["admin"] - d["lab"], 2)
        return sorted(out.values(), key=lambda d: -(abs(d["admin"]) + abs(d["lab"])))

    def _categories(self, nonsal, lab):
        cats = {}
        for a in nonsal:
            d = cats.setdefault(a["category"] or "Other",
                                {"category": a["category"] or "Other", "admin": 0.0, "lab": 0.0})
            d["admin"] += a["amount"]
        for t in lab:
            d = cats.setdefault(t["category"] or "Other",
                                {"category": t["category"] or "Other", "admin": 0.0, "lab": 0.0})
            d["lab"] += t["amount"]
        for d in cats.values():
            d["admin"] = round(d["admin"], 2)
            d["lab"] = round(d["lab"], 2)
            d["delta"] = round(d["admin"] - d["lab"], 2)
        return sorted(cats.values(), key=lambda d: -abs(d["delta"]))


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--db", default=DB)
    ap.add_argument("--fund", help="project number; default is every fund with a statement")
    ap.add_argument("--json", help="write the full report here")
    ap.add_argument("--limit", type=int, default=12, help="lines to print per list")
    a = ap.parse_args()

    au = Audit(a.db)
    funds = au.funds()
    if not funds:
        print("No admin statement loaded. Put the expense-detail .xlsx in data/raw/admin/ "
              "and re-import.")
        return 1
    codes = [a.fund] if a.fund else [f["code"] for f in funds]
    reports = {}
    money = lambda v: f"${v:>13,.2f}"
    for code in codes:
        rep = au.report(code)
        reports[code] = rep
        if "error" in rep:
            print(rep["error"])
            continue
        f, ns = rep["fund"], rep["nonsalary"]
        print(f"\n{'='*78}\n{f['name']}  ({code})   {f['min_date']} to {f['max_date']}\n{'='*78}")
        print(f"  the university has charged this fund   {money(f['total'])}")
        print(f"     of which salary                     {money(rep['salary']['admin'])}")
        print(f"     of which everything else            {money(ns['admin'])}")
        print(f"  your own log of orders and travel      {money(ns['lab'])}")
        print(f"  {'-'*74}")
        print(f"  difference to explain                  {money(ns['difference'])}")
        for b in ns["buckets"]:
            print(f"     {b['label']:<38} {money(b['amount'])}  ({b['n']} line(s))")
        print(f"  {'-'*74}")
        print(f"  unexplained                            {money(ns['checksum'])}"
              f"{'   <-- SHOULD BE ZERO' if abs(ns['checksum']) > 0.02 else '  ✓'}")
        print(f"\n  {ns['matched_n']} charge(s) matched to orders in your log.")

        if rep["unlogged"]:
            print(f"\n  Charged to the fund with nothing in your log "
                  f"({len(rep['unlogged'])}, ${sum(x['amount'] for x in rep['unlogged']):,.2f}):")
            for x in rep["unlogged"][:a.limit]:
                print(f"    {x['item_date']}  {x['amount']:>11,.2f}  {(x['supplier'] or '-')[:26]:28}"
                      f"{(x['comment'] or x['exp_type'] or '')[:40]}")
            if len(rep["unlogged"]) > a.limit:
                print(f"    ... and {len(rep['unlogged']) - a.limit} more")
        if rep["unposted"]:
            print(f"\n  In your log but never charged "
                  f"({len(rep['unposted'])}, ${sum(x['amount'] for x in rep['unposted']):,.2f}):")
            for x in rep["unposted"][:a.limit]:
                print(f"    {x['date']}  {x['amount']:>11,.2f}  {(x['vendor'] or '-')[:26]:28}"
                      f"{(x['label'] or '')[:40]}")
            if len(rep["unposted"]) > a.limit:
                print(f"    ... and {len(rep['unposted']) - a.limit} more")

        sal = rep["salary"]
        if sal["by_person"]:
            print(f"\n  Salary actually charged, against what you have committed "
                  f"(through {sal['through']}):")
            if not sal["has_fringe"]:
                print(f"    The statement has no fringe or tuition account line, so the comparison")
                print(f"    is against base pay. ${sal['lab_uplift']:,.2f} of fringe/tuition is")
                print(f"    committed on top and appears nowhere in it.")
            print(f"    {'person':<24}{'charged':>13}{'you commit':>13}{'difference':>13}")
            for d in sal["by_person"]:
                print(f"    {d['person'][:23]:<24}{d['admin']:>13,.2f}{d['compare_to']:>13,.2f}"
                      f"{d['delta']:>+13,.2f}")
            print(f"    {'':<24}{sal['admin']:>13,.2f}{sal['compare_to']:>13,.2f}"
                  f"{sal['admin'] - sal['compare_to']:>+13,.2f}")
    if a.json:
        json.dump(reports, open(a.json, "w"), indent=2, default=str)
        print(f"\n-> {a.json}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
