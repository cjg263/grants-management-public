#!/usr/bin/env python3
"""
Lab grants management - local app.

    python3 serve.py            # http://localhost:8000
    python3 serve.py --port 8080

Stdlib only (plus openpyxl for the import step). Nothing leaves this machine.

Data flow:
    Google Sheets  ->  data/raw/*.xlsx  ->  etl/extract.py  ->  grants.db  ->  this app
Edits you make in the app are written to etl/*.json overrides and re-applied on
every import, so a re-import never silently discards your corrections.
"""
import argparse, datetime as _dt, json, os, re, sqlite3, subprocess, sys, threading, urllib.parse, webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

ROOT = os.path.dirname(os.path.abspath(__file__))


def state_dir():
    """Where this machine keeps its own working files.

    The project folder lives in iCloud so it can follow you between machines, but a
    SQLite database is the one thing that must NOT sync: two machines writing to one
    synced .db file produce conflict copies and, eventually, a corrupt database. The
    database is derived data anyway - it is rebuilt from etl/*.json plus the .xlsx
    snapshots - so each machine builds its own copy outside iCloud.
    """
    d = os.environ.get("GM_STATE")
    if not d:
        if sys.platform == "darwin":
            d = os.path.expanduser("~/Library/Application Support/GrantsManagement")
        else:                       # Linux, including a Codespace
            d = os.path.join(os.environ.get("XDG_STATE_HOME")
                             or os.path.expanduser("~/.local/state"), "grants-management")
    os.makedirs(d, exist_ok=True)
    return d


STATE = state_dir()
DEBUG_LOG = os.path.join(STATE, "debug.log")


def dlog(kind, detail):
    """Append a line to debug.log. Used to diagnose what the browser actually sends."""
    import datetime as _dt
    line = f"{_dt.datetime.now().strftime('%H:%M:%S')}  {kind:14} {detail}\n"
    try:
        with open(DEBUG_LOG, "a") as f:
            f.write(line)
    except OSError:
        pass
    print(line, end="", flush=True)
DB = os.environ.get("GM_DB") or os.path.join(STATE, "grants.db")
WEB = os.path.join(ROOT, "web")
sys.path.insert(0, os.path.join(ROOT, "analysis"))
# date-range <-> semester arithmetic, shared with the importer so the two can never
# disagree about what a range of dates is worth in person-months
sys.path.insert(0, os.path.join(ROOT, "etl"))
import spans as SPAN
import settings as SETTINGS

# A clone has etl/examples/ but no live settings files. Seed them here, before anything
# reads one - see etl/settings.py for why the two are kept apart.
SETTINGS.ensure_settings()

# The calendar lives in etl/calendar.json and is read through etl/spans.py. SEMS is a
# function now rather than a tuple: the terms can be edited while the server is running,
# and a value captured at import would go on describing the calendar it started with.
def SEMS():
    return SPAN.names()


LOCK = threading.Lock()
PROJECTION_YEARS = 8      # how far past the current fiscal year to project salary


def current_fiscal_year():
    return SPAN.current_fiscal_year()


def db():
    cx = sqlite3.connect(DB)
    cx.row_factory = sqlite3.Row
    return cx


def rows(sql, args=()):
    with db() as cx:
        return [dict(r) for r in cx.execute(sql, args)]


def one(sql, args=()):
    r = rows(sql, args)
    return r[0] if r else None


def pkey(y, s):
    return y * 10 + SPAN.index_of(s)


def build_id():
    """Short fingerprint of the front end, so a stale browser tab is obvious."""
    import hashlib
    h = hashlib.sha256()
    for f in ("web/index.html", "serve.py"):
        p = os.path.join(ROOT, f)
        try:
            h.update(open(p, "rb").read())
        except OSError:
            pass
    return h.hexdigest()[:8]


def load_json(name):
    p = os.path.join(ROOT, "etl", name)
    return json.load(open(p)) if os.path.exists(p) else {}


def save_json(name, data):
    p = os.path.join(ROOT, "etl", name)
    tmp = p + ".tmp"
    with open(tmp, "w") as f:
        json.dump(data, f, indent=2)
    os.replace(tmp, p)


# ------------------------------------------------------------------ API
def runway_codes():
    """The funds the runway headline is drawn from, in order.

    Set `runway_grants` in etl/grants.json, or pick them on the Runway tab. Most labs
    track one - the flexible fund, since project grants are restricted to their projects
    and cannot absorb general costs - but money that is genuinely interchangeable can be
    tracked together and drawn down as one pot.

    With nothing set, fall back to the single largest active dollar grant, which is almost
    always the right guess and means a fresh install shows something sensible without
    being configured. `primary_fund` is the older single-value form and is still honoured.
    """
    cfg = load_json("grants.json") or {}
    live = {r["code"] for r in rows(
        "SELECT code FROM grants WHERE unit='dollars' AND " + status_sql())}

    picked = [c for c in (cfg.get("runway_grants") or []) if c in live]
    if picked:
        return picked
    one_code = cfg.get("primary_fund")
    if one_code and one_code in live:
        return [one_code]
    row = one("SELECT code FROM grants WHERE unit='dollars' AND status='active' "
              "ORDER BY COALESCE(starting_balance,0) DESC LIMIT 1")
    return [row["code"]] if row else []


def primary_fund_code():
    """The first tracked fund. What "is this THE fund" questions mean.

    Kept separate from runway_codes() because several things - the badge on a grant page,
    the fund held in reserve when deciding where to charge - are about one fund, not a set.
    """
    codes = runway_codes()
    return codes[0] if codes else None


def app_settings():
    """Names and labels that are this lab's, not the app's.

    Kept in a settings file so the app can be handed to another lab without their copy
    announcing somebody else's lab in the title bar.
    """
    cfg = load_json("app.json") or {}
    return {
        "lab_name": (cfg.get("lab_name") or "").strip() or "Lab",
        "app_title": (cfg.get("app_title") or "").strip() or None,
    }


def po_outstanding_rows():
    """Every OPEN blanket PO with what is committed on it but not yet charged.

    The same arithmetic the POs tab does - the ceiling (encumbrance lines, or a figure
    entered, plus money added by hand) less what has been drawn against it. It is one
    query rather than a walk over api_pos so a caller does not have to build that whole
    payload, and it turns on the same two constants so the views cannot disagree about a
    single PO.

    `category` is the one its own draws fall in, which is how the Analysis tab knows which
    budget the undrawn money belongs against. A PO with no draws yet has no category to
    infer, and is reported with None rather than guessed at.
    """
    out = []
    for p in rows(f"""
        SELECT b.grant_code,
               COALESCE(b.limit_override, (
                   SELECT COALESCE(SUM(t.total),0) FROM transactions t
                    WHERE t.po_number = b.po_number AND t.ledger_role IN {PO_LEDGER}
                      AND t.category = ?)) AS base,
               (SELECT COALESCE(SUM(i.amount),0) FROM po_increases i
                 WHERE i.po_number = b.po_number) AS added,
               COALESCE(b.charged_override, (
                   SELECT COALESCE(SUM(t.total),0) FROM transactions t
                    WHERE t.po_number = b.po_number AND t.ledger_role IN {PO_LEDGER}
                      AND (t.category IS NULL OR t.category <> ?))) AS charged,
               COALESCE(b.category, (
                   SELECT t.category FROM transactions t
                    WHERE t.po_number = b.po_number AND t.ledger_role IN {PO_LEDGER}
                      AND t.category IS NOT NULL AND t.category <> ?
                    GROUP BY t.category ORDER BY SUM(t.total) DESC LIMIT 1)) AS category
          FROM blanket_pos b
         WHERE b.status = 'open' AND b.grant_code IS NOT NULL AND TRIM(b.grant_code) <> ''
        """, (PO_CATEGORY, PO_CATEGORY, PO_CATEGORY)):
        left = round((p["base"] or 0) + (p["added"] or 0) - (p["charged"] or 0), 2)
        if left > 0:
            out.append({"grant_code": p["grant_code"], "category": p["category"], "left": left})
    return out


def po_outstanding_by_grant():
    """The same thing, summed by the fund each PO is filed under."""
    out = {}
    for p in po_outstanding_rows():
        out[p["grant_code"]] = round(out.get(p["grant_code"], 0) + p["left"], 2)
    return out


def api_overview():
    """Headline figures, built from the same per-term engine as the grant pages so the
    Overview cannot drift from them."""
    # Dollar sources only. A source awarded in person-months has no balance to draw down,
    # so every money column computed for it would be an award of zero against real salary
    # - a large negative balance for a fund that is not overspent and cannot be. Those are
    # reported in months, on the Runway tab.
    grants = []
    _PO_LEFT = po_outstanding_by_grant()
    for row in rows("""SELECT id, code, name, status, starting_balance FROM grants
                       WHERE unit = 'dollars'
                       ORDER BY status, starting_balance DESC"""):
        d = grant_by_year(row["id"])
        spent = sum(t["counted"] for t in d["terms"] if t["ended"])
        committed = sum(t["counted"] for t in d["terms"] if not t["ended"])
        award = d["award"]["total"]
        g = dict(row)
        g["award_total"] = award
        g["spent"] = round(spent, 2)
        # How much of this grant's open POs has not been drawn yet.
        #
        # This is NOT money to add to anything. Raising a PO logs its ceiling as an
        # ordinary order line with a date, and the draws against it are deliberately not
        # counted (they are `vendor_detail`), so the whole ceiling is ALREADY inside
        # `spent` or `committed` from the day it was raised - the app has been doing
        # encumbrance accounting all along. This figure is a subset of that, reported so
        # the Overview can show how much of the spend it already counts is a ceiling
        # nobody has drawn against. Adding it to spend, or taking it off the balance,
        # counts the same money twice.
        g["po_outstanding"] = _PO_LEFT.get(row["code"], 0)
        g["balance"] = round(award - spent, 2)
        g["committed"] = round(committed, 2)
        g["uncommitted"] = round(award - spent - committed, 2)
        g["over_budget_years"] = len(d["over_budget_years"])
        # when does this grant actually run dry? over-commitment only matters if the
        # money runs out soon - a projection five years out is not a problem today
        bal, gone, gone_date = award, None, None
        for t in sorted(d["terms"], key=lambda x: x["end_date"]):
            bal -= t["counted"]
            if bal < 0 and gone is None:
                gone, gone_date = f"{t['semester']} {t['cal_year']}", t["end_date"]
        g["exhausted"] = gone
        g["exhausted_date"] = gone_date
        if gone_date:
            import datetime as _d
            g["years_to_exhaustion"] = round(
                (_d.date.fromisoformat(gone_date) - _d.date.today()).days / 365.2425, 2)
        else:
            g["years_to_exhaustion"] = None
        grants.append(g)

    act = [g for g in grants if g["status"] == "active"]
    # unreviewed only, so this agrees with what the Data issues tab shows
    _done = set(load_json("issues.json").get("dismissed") or [])
    counts = {}
    for r in rows("SELECT severity, key FROM issues"):
        if r["key"] not in _done:
            counts[r["severity"]] = counts.get(r["severity"], 0) + 1
    return {
        "grants": grants,
        "totals": {
            "active_award": sum(g["award_total"] or 0 for g in act),
            "active_spent": sum(g["spent"] for g in act),
            "active_balance": sum(g["balance"] for g in act),
            "committed_spending": sum(g["committed"] for g in act),
            "uncommitted": sum(g["uncommitted"] for g in act),
            "pending_award": sum(g["award_total"] or 0 for g in grants if g["status"] == "pending"),
        },
        # Every funding source, whatever unit it holds. The `grants` list above is
        # dollars-only because it carries money arithmetic; this one is what pickers and
        # the Grants tab list from, so a source awarded in months is still reachable and
        # editable rather than being filtered out of the app it belongs to.
        "all_sources": rows("""SELECT g.code, g.name, g.status, g.unit, g.kind,
                                      g.covers_fringe, g.total_person_months,
                                      g.starting_balance,
                                      u.used_person_months, u.remaining_person_months
                               FROM grants g
                               LEFT JOIN v_pool_usage u ON u.code = g.code
                               ORDER BY g.unit, g.status, g.name"""),
        "primary_fund": primary_fund_code(),
        "settings": app_settings(),
        "scenario": {"include_pending": scenario_on(),
                     "pending_count": one("SELECT COUNT(*) n FROM grants "
                                          "WHERE status='pending'")["n"],
                     "pending_months": one("SELECT COALESCE(SUM(e.pm_salary),0) m FROM effort e "
                                           "JOIN grants g ON g.id=e.grant_id "
                                           "WHERE g.status='pending'")["m"]},
        "horizon_years": 2,
        "issue_counts": counts,
        "assignments_cleared": one("SELECT COUNT(*) n FROM effort")["n"] == 0,
        "people_count": one("SELECT COUNT(*) n FROM people WHERE role IN ('grad','postdoc','staff','pi')")["n"],
        "tx_count": one("SELECT COUNT(*) n FROM transactions WHERE ledger_role='canonical'")["n"],
    }


def salary_series():
    """Salary actually entered (up to the current fiscal year), followed by projected
    years that hold the latest rate flat. Projected rows carry projected=1."""
    actual = rows("""SELECT person_id, display_name, role, fiscal_year, fy_label,
                            base_salary, fringe_rate, apply_fringe, tuition_rate, apply_tuition,
                            tuition_eligible, fringe_amount, tuition_amount, annual_cost, monthly_cost
                     FROM v_person_cost ORDER BY display_name, fiscal_year""")
    cur = current_fiscal_year()
    out = []
    by_person = {}
    for r in actual:
        r["projected"] = 0
        out.append(r)
        by_person.setdefault(r["display_name"], []).append(r)
    for name, rs in by_person.items():
        last = max(rs, key=lambda r: r["fiscal_year"])
        # only project forward from the most recent year on file
        for fy in range(max(last["fiscal_year"] + 1, cur + 1), cur + 1 + PROJECTION_YEARS):
            p = dict(last)
            p["fiscal_year"] = fy
            p["fy_label"] = "FY" + str(fy)[2:]
            p["projected"] = 1
            p["projected_from"] = last["fiscal_year"]
            out.append(p)
    out.sort(key=lambda r: (r["display_name"], r["fiscal_year"]))
    return out


def SEM_MONTHS():
    """Each term's length in person-months, from the calendar."""
    return {t["name"]: t["months"] for t in SPAN.terms()}


def TERM_SPAN():
    """Each term's MM-DD boundaries, from the calendar."""
    return {t["name"]: (t["start_md"], t["end_md"]) for t in SPAN.terms()}


def fy_split(cal_year, semester):
    """A whole term's months by fiscal year, per the configured fiscal-year start."""
    return SPAN.fy_split(cal_year, semester)


def term_end(cal_year, semester):
    """Last calendar day of a term."""
    return SPAN.term_window(cal_year, semester)[1]


def fy_of_iso(iso):
    """Fiscal year containing a date string, per the configured fiscal-year start."""
    if not iso or len(iso) < 7:
        return None
    return SPAN.fy_of(iso)


# ---------------------------------------------------------------- what-if mode
# A pending grant funds nothing until it is awarded. Modelling one has to be a mode you
# switch on deliberately: otherwise moving someone onto a proposal you have not won makes
# the fund paying them today look healthier than it is.
_REQ = threading.local()


def scenario_on():
    """Are pending grants being counted? A request may override the saved setting."""
    v = getattr(_REQ, "include_pending", None)
    if v is not None:
        return bool(v)
    return bool((load_json("scenario.json") or {}).get("include_pending"))


def set_scenario_for_request(v):
    _REQ.include_pending = v


def status_sql(col="status"):
    """SQL for 'the grants that count'. No user input reaches this."""
    return f"{col} IN ('active','pending')" if scenario_on() else f"{col} = 'active'"


def spendable_sql(col="status"):
    """SQL for 'the funding sources that hold MONEY'.

    Every funding source lives in `grants` now, including the ones awarded in
    person-months - a T32 slot, months the department has committed. Those hold time, not
    a balance, so they cannot be charged for an order, cannot carry a travel budget and
    cannot appear in a dollar runway. Anywhere money is being spent or projected asks for
    this rather than status_sql().
    """
    return status_sql(col) + " AND unit = 'dollars'"


def funded_effort_sql(alias="e"):
    """Effort only counts as funding if its grant counts. Assignments to a pending grant
    are inert until what-if mode is on."""
    if scenario_on():
        return ""
    return (f" AND ({alias}.grant_id IS NULL OR {alias}.grant_id IN "
            f"(SELECT id FROM grants WHERE status='active'))")


def write_runway_tracked(body):
    """Choose which funds the runway headline is drawn from.

    Only dollar sources can be tracked: a person-month source holds no balance, so there
    is nothing for a runway to draw down. An empty selection is allowed and means "decide
    for me" - the largest active dollar grant - rather than "track nothing", because a
    runway of nothing is not a useful thing to be able to configure.
    """
    codes = body.get("codes")
    if codes is None:
        return {"error": "no selection given"}
    if not isinstance(codes, list):
        return {"error": "expected a list of project numbers"}

    known = {r["code"]: r["name"] for r in rows(
        "SELECT code, name FROM grants WHERE unit='dollars'")}
    bad = [c for c in codes if c not in known]
    if bad:
        return {"error": ("not a fund measured in dollars: " + ", ".join(bad[:3])
                          + " — only those can be drawn down by a runway")}

    seen, clean = set(), []
    for c in codes:
        if c not in seen:
            seen.add(c)
            clean.append(c)

    cfg = load_json("grants.json")
    cfg["runway_grants"] = clean
    cfg.setdefault("_runway_grants_note",
                   "The funds the runway headline is drawn from, in order. Several are "
                   "treated as one pot, so only list money that is genuinely "
                   "interchangeable - a project grant cannot absorb another project's "
                   "costs. Empty means the largest active dollar grant.")
    # primary_fund is the older single-value form; keep the two from disagreeing
    cfg["primary_fund"] = clean[0] if clean else None
    save_json("grants.json", cfg)

    now = runway_codes()
    names = [known.get(c, c) for c in now]
    note = ("tracking " + (" + ".join(names) if names else "nothing")
            + (" — chosen for you, nothing is set" if not clean and names else ""))
    return {"ok": True, "persisted_to": "etl/grants.json", "tracked": now,
            "saved_note": note}


def _po_increases_of(cfg, num):
    """The money-added entries on file for a PO, cleaned up and in order."""
    for p in (cfg.get("pos") or []):
        if p.get("po_number") != num:
            continue
        out = []
        for inc in (p.get("increases") or []):
            try:
                amt = float(inc.get("amount"))
            except (TypeError, ValueError):
                continue
            out.append({"seq": int(inc.get("seq") or len(out) + 1),
                        "dated": (inc.get("dated") or None),
                        "amount": round(amt, 2),
                        "note": (inc.get("note") or None)})
        out.sort(key=lambda i: (i["dated"] is None, i["dated"] or "", i["seq"]))
        return out
    return []


def _sync_po_increases(cx, num, increases, drop=()):
    """Rewrite a PO's money-added rows to match the file. Called inside a db() block."""
    for d in (drop or (num,)):
        cx.execute("DELETE FROM po_increases WHERE po_number=?", (d,))
    for inc in (increases or []):
        cx.execute("INSERT INTO po_increases (po_number,seq,dated,amount,note) "
                   "VALUES(?,?,?,?,?)",
                   (num, inc["seq"], inc["dated"], inc["amount"], inc["note"]))


def write_po(body):
    """Add or edit one blanket purchase order."""
    num = (body.get("po_number") or "").strip()
    if not num:
        return {"error": "a PO number is required"}
    # An edit says which record it is editing; an add does not. Without that distinction,
    # adding a PO whose number already exists silently overwrites the one on file - which
    # is data loss dressed up as a save.
    prev = (body.get("prev_number") or "").strip()
    is_new = not prev
    if is_new:
        prev = num

    cfg = load_json("blanket_pos.json")
    cfg.setdefault("pos", [])
    clash = any(p.get("po_number") == num for p in cfg["pos"])
    if clash and (is_new or num != prev):
        return {"error": f"{num!r} is already on the list — edit that one instead"}

    for label, key in (("opened", "opened"), ("expires", "expires")):
        d = (body.get(key) or "").strip()
        if d and not SPAN.parse_iso(d):
            return {"error": f"{label} date {d!r} is not a date - use YYYY-MM-DD"}
    opened = (body.get("opened") or "").strip() or None
    expires = (body.get("expires") or "").strip() or None
    if opened and expires and expires < opened:
        return {"error": "it expires before it was opened"}

    def money_or_none(k):
        v = body.get(k)
        if v in (None, ""):
            return None
        try:
            return float(v)
        except (TypeError, ValueError):
            raise ValueError(f"{k} must be a number")
    try:
        lim, charged = money_or_none("limit"), money_or_none("charged")
    except ValueError as e:
        return {"error": str(e)}
    for label, v in (("limit", lim), ("charged", charged)):
        if v is not None and v < 0:
            return {"error": f"{label} cannot be negative"}

    entry = {"po_number": num,
             "vendor": (body.get("vendor") or "").strip() or None,
             "grant_code": (body.get("grant_code") or "").strip() or None,
             "opened": opened, "expires": expires,
             "status": "closed" if body.get("status") == "closed" else "open",
             # which budget the money still on it belongs against; blank means "work it
             # out from what has been drawn"
             "category": (body.get("category") or "").strip() or None,
             "notes": (body.get("notes") or "").strip() or None,
             "source": body.get("source") or "app"}
    if lim is not None:
        entry["limit"] = lim
    if charged is not None:
        entry["charged"] = charged
    # Money added to the PO belongs to the PO, not to this form. Editing the vendor - or
    # renaming the number - must carry it across, or the ceiling silently drops.
    kept = _po_increases_of(cfg, prev) or _po_increases_of(cfg, num)
    if kept:
        entry["increases"] = kept

    cfg["pos"] = [p for p in cfg["pos"] if p.get("po_number") not in (num, prev)] + [entry]
    cfg["pos"].sort(key=lambda p: p.get("po_number") or "")
    save_json("blanket_pos.json", cfg)

    with db() as cx:
        cx.execute("DELETE FROM blanket_pos WHERE po_number IN (?,?)", (num, prev))
        cx.execute("""INSERT INTO blanket_pos
                      (po_number,vendor,grant_code,opened,expires,limit_override,
                       charged_override,status,category,notes,source)
                      VALUES(?,?,?,?,?,?,?,?,?,?,?)""",
                   (num, entry["vendor"], entry["grant_code"], opened, expires,
                    lim, charged, entry["status"], entry["category"], entry["notes"],
                    entry["source"]))
        _sync_po_increases(cx, num, kept, drop=(num, prev))

    note = f"{num}" + (f" · {entry['vendor']}" if entry["vendor"] else "")
    if num != prev:
        note = f"{prev} → {note}"
    return {"ok": True, "persisted_to": "etl/blanket_pos.json", "po_number": num,
            "saved_note": note + " saved"}


def remove_po(body):
    """Take a blanket PO off the list. The order lines carrying it are untouched."""
    num = (body.get("po_number") or "").strip()
    if not num:
        return {"error": "which PO?"}
    cfg = load_json("blanket_pos.json")
    before = len(cfg.get("pos") or [])
    cfg["pos"] = [p for p in (cfg.get("pos") or []) if p.get("po_number") != num]
    if len(cfg["pos"]) == before:
        return {"error": f"{num!r} is not on file"}
    save_json("blanket_pos.json", cfg)
    with db() as cx:
        cx.execute("DELETE FROM blanket_pos WHERE po_number=?", (num,))
        cx.execute("DELETE FROM po_increases WHERE po_number=?", (num,))
    n = one("SELECT COUNT(*) n FROM transactions WHERE po_number=? AND ledger_role='canonical'",
            (num,))["n"]
    return {"ok": True, "persisted_to": "etl/blanket_pos.json",
            "saved_note": (f"{num} removed from the PO list"
                           + (f" · its {n} order line(s) are untouched" if n else ""))}


def write_po_money(body):
    """Add money to an existing blanket PO, or edit one such addition.

    A top-up normally reaches the app on its own: purchasing raises the ceiling, a line
    carrying the PO number appears in the order log, and the ceiling goes up with it. This
    is for the top-up that never lands there - agreed by phone or email, with nothing to
    import. It is ADDED to the ceiling rather than replacing it, so it composes with both
    the order log and a ceiling entered by hand.
    """
    num = (body.get("po_number") or "").strip()
    if not num:
        return {"error": "which PO?"}
    cfg = load_json("blanket_pos.json")
    if not any(p.get("po_number") == num for p in (cfg.get("pos") or [])):
        return {"error": f"{num!r} is not on the PO list — add the PO first"}

    v = body.get("amount")
    try:
        amount = round(float(v), 2)
    except (TypeError, ValueError):
        return {"error": "how much is being added? enter an amount"}
    if amount == 0:
        return {"error": "adding nothing would not change the ceiling"}

    dated = (body.get("dated") or "").strip() or None
    if dated and not SPAN.parse_iso(dated):
        return {"error": f"the date {dated!r} is not a date - use YYYY-MM-DD"}

    incs = _po_increases_of(cfg, num)
    seq = body.get("seq")
    seq = int(seq) if str(seq or "").strip().lstrip("-").isdigit() else None
    if seq is not None and not any(i["seq"] == seq for i in incs):
        return {"error": "that addition is no longer on file — reopen the PO"}
    entry = {"seq": seq if seq is not None else (max([i["seq"] for i in incs], default=0) + 1),
             "dated": dated, "amount": amount,
             "note": (body.get("note") or "").strip() or None}
    incs = [i for i in incs if i["seq"] != entry["seq"]] + [entry]
    incs.sort(key=lambda i: (i["dated"] is None, i["dated"] or "", i["seq"]))

    for p in cfg["pos"]:
        if p.get("po_number") == num:
            p["increases"] = incs
    save_json("blanket_pos.json", cfg)
    with db() as cx:
        _sync_po_increases(cx, num, incs)

    # The whole point of an addition is that the order log missed it. Say so when the log
    # looks like it did not, rather than quietly raising the ceiling twice for one top-up.
    dup = _po_money_clash(num, entry)
    note = f"${amount:,.2f} added to {num}" + (f" on {dated}" if dated else "")
    if dup:
        note += (f" · careful: the order log already carries a ${amount:,.2f} line on this"
                 f" PO{' dated ' + dup if dup != '?' else ''}, so the ceiling may now count"
                 f" the same top-up twice")
    return {"ok": True, "persisted_to": "etl/blanket_pos.json", "po_number": num,
            "seq": entry["seq"], "clash": dup, "saved_note": note}


def remove_po_money(body):
    """Take back one addition to a PO's ceiling."""
    num = (body.get("po_number") or "").strip()
    seq = body.get("seq")
    if not num or not str(seq or "").strip().lstrip("-").isdigit():
        return {"error": "which addition?"}
    seq = int(seq)
    cfg = load_json("blanket_pos.json")
    incs = _po_increases_of(cfg, num)
    gone = next((i for i in incs if i["seq"] == seq), None)
    if not gone:
        return {"error": "that addition is not on file"}
    incs = [i for i in incs if i["seq"] != seq]
    for p in cfg["pos"]:
        if p.get("po_number") == num:
            if incs:
                p["increases"] = incs
            else:
                p.pop("increases", None)
    save_json("blanket_pos.json", cfg)
    with db() as cx:
        _sync_po_increases(cx, num, incs)
    return {"ok": True, "persisted_to": "etl/blanket_pos.json",
            "saved_note": f"${gone['amount']:,.2f} taken back off {num}"}


def _po_money_clash(num, inc):
    """The date of an order line that looks like the same top-up, or None.

    Same PO, same amount, within 45 days. Returns '?' when the line carries no date - it
    still matches on amount, and saying nothing would be the more misleading answer.
    """
    when = SPAN.parse_iso(inc["dated"] or "")
    for r in rows("SELECT date_ordered, ROUND(total,2) total FROM transactions "
                  "WHERE po_number=? AND ledger_role='canonical'", (num,)):
        if r["total"] != inc["amount"]:
            continue
        other = SPAN.parse_iso(r["date_ordered"] or "")
        if when and other and abs((other - when).days) > 45:
            continue
        return r["date_ordered"] or "?"
    return None


def write_po_ignore(body):
    """Stop offering a PO#-column value as a blanket PO - a card, a charge string."""
    num = (body.get("po_number") or "").strip()
    if not num:
        return {"error": "which value?"}
    cfg = load_json("blanket_pos.json")
    ig = [x for x in (cfg.get("ignore_po_numbers") or []) if str(x).strip().lower() != num.lower()]
    if not body.get("undo"):
        ig.append(num)
    cfg["ignore_po_numbers"] = sorted(set(ig))
    save_json("blanket_pos.json", cfg)
    return {"ok": True, "persisted_to": "etl/blanket_pos.json",
            "saved_note": (f"{num} will not be suggested again" if not body.get("undo")
                           else f"{num} can be suggested again")}


def write_scenario(body):
    cfg = load_json("scenario.json")
    cfg["include_pending"] = bool(body.get("include_pending"))
    save_json("scenario.json", cfg)
    n = one("SELECT COUNT(*) n FROM grants WHERE status='pending'")["n"]
    return {"ok": True, "persisted_to": "etl/scenario.json",
            "include_pending": cfg["include_pending"],
            "saved_note": (f"what-if mode on - {n} pending grant(s) now counted"
                           if cfg["include_pending"] else
                           "what-if mode off - pending grants count for nothing")}


def grant_by_year(gid, today=None, group_by="fiscal"):
    """Actual and expected spend for one grant, by fiscal year.

    Per TERM: once a term has ended, what it cost is what was actually charged. A term
    still open uses the projection, or its actual if that has already overrun it.

    The two are apportioned to fiscal years differently, because they are different
    kinds of thing. Real spending has a real date, so it lands wholly in the fiscal
    year of that date - a purchase made in July belongs entirely to the new fiscal
    year. A projection is spread over a term, so it splits with the term.
    """
    import datetime as _dt
    today = today or _dt.date.today()

    grow = one("SELECT code, start_date, end_date FROM grants WHERE id=?", (gid,))
    code = grow["code"] if grow else None
    g_start = grow["start_date"] if grow else None
    g_end = grow["end_date"] if grow else None

    # The final fiscal year of the award. Nothing past it is reported: you cannot spend
    # a grant after it has ended, so projecting into that space would mislead.
    final_fy = fy_of_iso(g_end) if g_end else None

    TERM_DAYS = {"Spring": ("01-01", "05-14"), "Summer": ("05-15", "08-14"),
                 "Fall": ("08-15", "12-31")}

    def outside_period(cal_year, semester):
        b = TERM_DAYS.get(semester)
        if not b or (not g_start and not g_end):
            return False
        lo, hi = f"{cal_year}-{b[0]}", f"{cal_year}-{b[1]}"
        return bool((g_start and hi < g_start) or (g_end and lo > g_end))

    def in_award(lo_iso, hi_iso):
        """Fraction of a date span that lies inside the award, by days."""
        import datetime as _d
        lo = _d.date.fromisoformat(lo_iso)
        hi = _d.date.fromisoformat(hi_iso)
        a = _d.date.fromisoformat(g_start) if g_start else lo
        b = _d.date.fromisoformat(g_end) if g_end else hi
        f, t = max(lo, a), min(hi, b)
        span = (hi - lo).days + 1
        return 0.0 if t < f else ((t - f).days + 1) / span

    def fy_slice(cal_year, semester, fy):
        """Calendar span of the part of a term that falls in one fiscal year."""
        lo_md, hi_md = TERM_DAYS[semester]
        lo, hi = f"{cal_year}-{lo_md}", f"{cal_year}-{hi_md}"
        if semester != "Summer":
            return lo, hi
        return (lo, f"{cal_year}-06-30") if fy == cal_year else (f"{cal_year}-07-01", hi)
    # A restricted category is only projected for the one fund that carries it.
    rates = [r for r in rows("""SELECT category, per_person_month, per_year_flat, restricted_to,
                                       scope FROM supply_rates""")
             if not r["restricted_to"] or r["restricted_to"] == code]
    grant_rates = [r for r in rates if r["scope"] != "lab"]
    lab_rates = [r for r in rates if r["scope"] == "lab"]
    rate_total = sum(r["per_person_month"] for r in grant_rates)
    lab_rate_total = sum(r["per_person_month"] for r in lab_rates)
    # a flat charge follows its category's scope: a lab-wide flat applies while the LAB
    # has supply months, a grant-scoped one while this grant does
    flat = {r["category"]: r["per_year_flat"] for r in rates if r["per_year_flat"]}
    flat_grant = {r["category"]: r["per_year_flat"] for r in rates
                  if r["per_year_flat"] and r["scope"] != "lab"}
    flat_lab = {r["category"]: r["per_year_flat"] for r in rates
                if r["per_year_flat"] and r["scope"] == "lab"}
    flat_total = sum(flat.values())

    # lab-wide categories are driven by everyone's supply months, per term
    lab_months = {}
    for r in rows("""SELECT cal_year, semester, SUM(pm_supplies) m FROM effort
                     GROUP BY cal_year, semester"""):
        lab_months[(r["cal_year"], r["semester"])] = r["m"] or 0

    terms = {}

    def term(y, sem):
        return terms.setdefault((y, sem), {
            "cal_year": y, "semester": sem, "actual": 0.0, "actual_by_fy": {},
            "salary_months": 0.0, "supply_months": 0.0, "expected_salary": 0.0})

    def term_of_iso(iso):
        """Which term a date falls in. The date beats the sheet's own Year/Semester
        columns, which disagree with it on some rows."""
        if not iso or len(iso) < 10:
            return None
        y, m, d = int(iso[:4]), int(iso[5:7]), int(iso[8:10])
        if (m, d) <= (5, 14):
            return (y, "Spring")
        if (m, d) <= (8, 14):
            return (y, "Summer")
        return (y, "Fall")

    def add_actual(cal_year, semester, iso, amt):
        dated = term_of_iso(iso)
        if dated:
            y, sem = dated
        else:
            y, sem = cal_year, (semester if semester in SEM_MONTHS() else SPAN.names()[-1])
        t = term(y, sem)
        t["actual"] += amt or 0
        # a real charge lands in the fiscal year of its own date
        fy = fy_of_iso(iso) or fy_split(y, sem)[-1][0]
        t["actual_by_fy"][fy] = t["actual_by_fy"].get(fy, 0.0) + (amt or 0)

    for r in rows("""SELECT cal_year, semester, date_ordered, SUM(total) amt FROM transactions
                     WHERE grant_id=? AND ledger_role='canonical' AND cal_year IS NOT NULL
                     GROUP BY cal_year, semester, date_ordered""", (gid,)):
        add_actual(r["cal_year"], r["semester"], r["date_ordered"], r["amt"])
    for r in rows("""SELECT cal_year, semester, start_date, SUM(total) amt FROM travel
                     WHERE grant_id=? AND cal_year IS NOT NULL
                     GROUP BY cal_year, semester, start_date""", (gid,)):
        add_actual(r["cal_year"], r["semester"], r["start_date"], r["amt"])
    for r in rows("""SELECT cal_year, semester, SUM(salary_fringe) sal, SUM(pm_salary) pms,
                            SUM(pm_supplies) pmsup
                     FROM effort WHERE grant_id=? GROUP BY cal_year, semester""", (gid,)):
        t = term(r["cal_year"], r["semester"])
        t["expected_salary"] += r["sal"] or 0
        t["salary_months"] += r["pms"] or 0
        t["supply_months"] += r["pmsup"] or 0

    # Somebody assigned to a grant you have not won yet still has to be paid. Unless
    # what-if mode is on, those commitments fall back onto the fund of last resort - the
    # startup fund - which is what makes the two runway figures worth comparing.
    absorbed = 0.0
    is_primary = code == primary_fund_code()
    if is_primary and not scenario_on():
        for r in rows("""SELECT e.cal_year, e.semester, SUM(e.salary_fringe) sal,
                                SUM(e.pm_salary) pms, SUM(e.pm_supplies) pmsup
                         FROM effort e JOIN grants g ON g.id = e.grant_id
                         WHERE g.status = 'pending'
                         GROUP BY e.cal_year, e.semester"""):
            t = term(r["cal_year"], r["semester"])
            t["expected_salary"] += r["sal"] or 0
            t["salary_months"] += r["pms"] or 0
            t["supply_months"] += r["pmsup"] or 0
            absorbed += r["sal"] or 0

    # NB: the per-term variable below is called `basis`; the grouping mode is `group_by`.
    # These were once the same name, which silently forced every view to calendar years.
    years, term_list = {}, []

    def slot(fy):
        return years.setdefault(fy, {"fiscal_year": fy,
                                     "fy_label": ("FY" + str(fy)[2:]) if group_by == "fiscal" else str(fy),
                                     "actual": 0.0, "expected": 0.0, "counted": 0.0,
                                     "salary": 0.0, "flat": 0.0, "salary_months": 0.0, "supply_months": 0.0,
                                     "expected_salary": 0.0, "expected_supplies": 0.0,
                                     "by_category": {}, "bases": set(), "open": False,
                                     "lab_supply_months": 0.0})

    hidden = {"terms": 0, "counted": 0.0, "actual": 0.0, "after": None}

    for (y, sem), t in sorted(terms.items()):
        # a term sitting entirely past the award end is not reported at all
        if final_fy is not None and min(fy for fy, _ in fy_split(y, sem)) > final_fy:
            hidden["terms"] += 1
            hidden["actual"] += t["actual"]
            hidden["counted"] += t["expected_salary"] + t["supply_months"] * rate_total
            hidden["after"] = f"FY{str(final_fy)[2:]}"
            continue
        lab_m = lab_months.get((y, sem), 0.0)
        exp_sup = t["supply_months"] * rate_total + lab_m * lab_rate_total
        expected = t["expected_salary"] + exp_sup
        ended = term_end(y, sem) < today
        # Salary is only ever recorded in the effort table, so it counts in every term.
        # Non-salary spend has both a record and a projection: once the term has ended the
        # record wins; while it is open the projection stands unless real spending passed it.
        use_actual = ended or t["actual"] > exp_sup
        nonsalary = t["actual"] if use_actual else exp_sup
        counted = t["expected_salary"] + nonsalary
        basis = "actual" if use_actual else "expected"
        term_list.append({"cal_year": y, "semester": sem, "ended": ended, "basis": basis,
                          "actual": round(t["actual"], 2), "expected": round(expected, 2),
                          "counted": round(counted, 2),
                          "salary": round(t["expected_salary"], 2),
                          "nonsalary_counted": round(nonsalary, 2),
                          "projected_supplies": round(exp_sup, 2),
                          "end_date": str(term_end(y, sem)),
                          "outside_period": outside_period(y, sem),
                          "salary_months": round(t["salary_months"], 2),
                          "supply_months": round(t["supply_months"], 2)})

        # Fiscal view splits a summer term across two years; calendar view keeps a term
        # whole in its own year, which is how the spreadsheet's blocks are laid out.
        parts = fy_split(y, sem) if group_by == "fiscal" else [(y, SEM_MONTHS()[sem])]
        total_m = sum(m for _, m in parts)

        # non-salary actuals: by the dates of the charges themselves
        actual_map = t["actual_by_fy"] if group_by == "fiscal" else {y: t["actual"]}
        for fy, amt in actual_map.items():
            sl = slot(fy)
            sl["actual"] += amt
            if use_actual:
                sl["counted"] += amt
        # salary and the supply projection: spread with the term
        # Person-months in a cell are an explicit quantity - if a term is only half
        # covered by the award, that is already reflected in the number entered. So the
        # award window decides WHICH fiscal years a term feeds, never HOW MUCH: the
        # shares are renormalised over the overlapping slices so the total is preserved.
        if g_start or g_end:
            weights = [(fy, m * in_award(*fy_slice(y, sem, fy))) for fy, m in parts]
            live = [(fy, w) for fy, w in weights if w > 0]
            parts = live if live else parts
            total_m = sum(w for _, w in parts) or 1.0

        for fy, m in parts:
            share = m / total_m
            sl = slot(fy)
            sl["expected"] += expected * share
            sl["salary"] += t["expected_salary"] * share
            sl["counted"] += t["expected_salary"] * share
            sl["salary_months"] += t["salary_months"] * share
            sl["supply_months"] += t["supply_months"] * share
            sl["lab_supply_months"] = sl.get("lab_supply_months", 0.0) + lab_m * share
            sl["expected_salary"] += t["expected_salary"] * share
            sl["expected_supplies"] += exp_sup * share
            sl["bases"].add(basis)
            if not ended:
                sl["open"] = True
            if not use_actual:
                sl["counted"] += exp_sup * share

    if final_fy is not None:
        for fy in [k for k in years if k > final_fy]:
            sl = years.pop(fy)
            hidden["counted"] += sl["counted"]
            hidden["actual"] += sl["actual"]
            hidden["after"] = f"FY{str(final_fy)[2:]}"
    for fy, sl in years.items():
        sm = sl["supply_months"]
        lm = sl.get("lab_supply_months", 0.0)
        for r in rates:
            months = lm if r["scope"] == "lab" else sm
            amt = months * r["per_person_month"]
            if amt:
                sl["by_category"][r["category"]] = round(amt, 2)
        # per-year flat costs are a projection, so they apply only while the year is open
        if sl["open"]:
            applied = 0.0
            for cat, v in flat_grant.items():
                if sm > 0:
                    sl["by_category"][cat] = round(sl["by_category"].get(cat, 0) + v, 2)
                    applied += v
            for cat, v in flat_lab.items():
                if lm > 0:
                    sl["by_category"][cat] = round(sl["by_category"].get(cat, 0) + v, 2)
                    applied += v
            if applied:
                sl["flat"] = applied
                sl["expected_supplies"] += applied
                sl["expected"] += applied
                sl["counted"] += applied
        b = sl.pop("bases")
        sl["basis"] = "actual" if b == {"actual"} else ("expected" if b == {"expected"} else "mixed")
        sl["lab_supply_months"] = round(sl.get("lab_supply_months", 0.0), 2)
        for k in ("actual", "expected", "counted", "salary", "salary_months", "supply_months",
                  "expected_salary", "expected_supplies", "flat"):
            sl[k] = round(sl[k], 2)

    budgets = {r["fiscal_year"]: r for r in rows(
        "SELECT fiscal_year, salary, supplies, travel, note FROM grant_budgets WHERE grant_code=?",
        (code,))}
    travel_ok = bool((one("SELECT travel_allowed FROM grants WHERE id=?", (gid,)) or
                      {"travel_allowed": 1})["travel_allowed"])
    # actual travel already charged, by fiscal year of the trip's own date
    travel_actual = {}
    for r in rows("""SELECT start_date, cal_year, semester, SUM(total) amt FROM travel
                     WHERE grant_id=? GROUP BY start_date, cal_year, semester""", (gid,)):
        fy = fy_of_iso(r["start_date"]) or (fy_split(r["cal_year"], r["semester"])[-1][0]
                                           if r["cal_year"] else None)
        if fy:
            travel_actual[fy] = travel_actual.get(fy, 0.0) + (r["amt"] or 0)
    out_years = [years[k] for k in sorted(years)]
    for y in out_years:
        fy = y["fiscal_year"]
        b = budgets.get(fy)
        # Travel is not derived from person-months. An open year carries whatever is left
        # of its travel budget; a closed year carries only what was actually spent.
        t_actual = round(travel_actual.get(fy, 0.0), 2)
        sep = "Travel" in set(load_json("supply_rates.json").get("budgeted_separately") or [])
        t_budget = round((b["travel"] if b else 0.0), 2) if (travel_ok and sep) else 0.0
        t_planned = round(max(0.0, t_budget - t_actual), 2) if y["open"] else 0.0
        y["travel_actual"] = t_actual
        y["travel_budget"] = t_budget
        y["travel_planned"] = t_planned
        y["travel_allowed"] = travel_ok
        if t_planned:
            y["counted"] = round(y["counted"] + t_planned, 2)
            y["expected"] = round(y["expected"] + t_planned, 2)
        y["budget_salary"] = b["salary"] if b else None
        y["budget_supplies"] = b["supplies"] if b else None
        y["budget_travel"] = (b["travel"] if b else None)
        y["budget_total"] = (b["salary"] + b["supplies"] + (b["travel"] or 0)) if b else None
        y["budget_note"] = b["note"] if b else None
        actual_sal = y["salary"]
        actual_sup = y["counted"] - y["salary"]
        y["var_salary"] = round(actual_sal - b["salary"], 2) if b else None
        y["var_supplies"] = round(actual_sup - b["supplies"], 2) if b else None
        y["var_total"] = round(y["counted"] - (b["salary"] + b["supplies"]), 2) if b else None
    # a budget for a year with no activity should still show
    for fy, b in budgets.items():
        if fy in years:
            continue
        if final_fy is not None and fy > final_fy:
            continue
        out_years.append({"fiscal_year": fy,
                          "fy_label": ("FY" + str(fy)[2:]) if group_by == "fiscal" else str(fy),
                          "actual": 0.0, "expected": 0.0, "counted": 0.0, "salary": 0.0,
                          "flat": 0.0, "salary_months": 0.0, "supply_months": 0.0,
                          "lab_supply_months": 0.0, "expected_salary": 0.0,
                          "expected_supplies": 0.0, "by_category": {}, "basis": "expected",
                          "open": True,
                          "budget_salary": b["salary"], "budget_supplies": b["supplies"],
                          "budget_travel": b["travel"],
                          "travel_actual": round(travel_actual.get(fy, 0.0), 2),
                          "travel_budget": b["travel"], "travel_planned": 0.0,
                          "travel_allowed": travel_ok,
                          "budget_total": b["salary"] + b["supplies"] + (b["travel"] or 0),
                          "budget_note": b["note"],
                          "var_salary": round(-b["salary"], 2),
                          "var_supplies": round(-b["supplies"], 2),
                          "var_total": round(-(b["salary"] + b["supplies"]), 2)})
    out_years.sort(key=lambda r: r["fiscal_year"])

    budget_sum = round(sum((b["salary"] + b["supplies"]) for b in budgets.values()), 2)
    starting = one("SELECT starting_balance FROM grants WHERE id=?", (gid,))["starting_balance"] or 0
    award_total = budget_sum if budgets else starting

    # years spending faster than their own budget
    over = [{"fy_label": y["fy_label"], "fiscal_year": y["fiscal_year"],
             "budget": y["budget_total"], "counted": y["counted"],
             "over": round(y["counted"] - y["budget_total"], 2),
             "basis": y["basis"]}
            for y in out_years
            if y.get("budget_total") and y["counted"] > y["budget_total"] + 0.5]

    running, exhausted_fy = award_total, None
    for y in out_years:
        running -= y["counted"]
        y["balance_after"] = round(running, 2)
        if running < 0 and exhausted_fy is None:
            exhausted_fy = y["fy_label"]

    return {"years": out_years,
            "terms": term_list,
            "award": {"total": round(award_total, 2),
                      "budget_sum": budget_sum,
                      "starting_balance": round(starting, 2),
                      "from_budget": bool(budgets),
                      "mismatch": (round(budget_sum - starting, 2)
                                   if budgets and abs(budget_sum - starting) > 0.5 else None)},
            "over_budget_years": over,
            "exhausted_fy": exhausted_fy,
            "balance_end": round(running, 2),
            "group_by": group_by,
            "today": str(today),
            "scenario": {"include_pending": scenario_on(),
                         "absorbed_from_pending": round(absorbed, 2)},
            "supply_rate_total": round(rate_total, 2),
            "lab_rate_total": round(lab_rate_total, 2),
            "travel_allowed": travel_ok,
            "travel_separate": "Travel" in set(
                load_json("supply_rates.json").get("budgeted_separately") or []),
            "award_period": {"start": g_start, "end": g_end,
                             "final_fy": final_fy,
                             "final_fy_label": f"FY{str(final_fy)[2:]}" if final_fy else None},
            "hidden_past_award": {"terms": hidden["terms"],
                                  "counted": round(hidden["counted"], 2),
                                  "actual": round(hidden["actual"], 2),
                                  "after": hidden["after"]},
            "flat_total": round(flat_total, 2),
            "rates": rates}


def api_runway(mode="commitments"):
    """Runway for the primary fund, drawn down term by term.

    Uses the same engine as the grant page - grant_by_year - so the two agree. Project
    grants are restricted to their projects and cannot absorb general lab costs, so the
    runway question is about the flexible fund, not a pool of everything.
    """
    cfg = load_json("grants.json")
    tracked = runway_codes()
    primary = tracked[0] if tracked else None
    g = one("SELECT id, code, name, starting_balance FROM grants WHERE code=?", (primary,)) \
        if primary else None

    # One fund is the ordinary case and behaves exactly as it always has. Several are
    # drawn down as one pot: their awards add up and each term subtracts what all of them
    # spent that term. Only do that for money that is genuinely interchangeable - a
    # project grant cannot absorb another project's costs.
    picked = [r for r in rows(
        "SELECT id, code, name, starting_balance FROM grants WHERE code IN (%s)"
        % ",".join("?" * len(tracked)), tuple(tracked))] if tracked else []
    order = {c: i for i, c in enumerate(tracked)}
    picked.sort(key=lambda r: order.get(r["code"], 99))

    curve, exhausted, exhausted_date = [], None, None
    by_year, terms = [], []
    award_total = 0.0
    if picked:
        merged = {}
        for row in picked:
            d = grant_by_year(row["id"])
            award_total += d["award"]["total"] or 0
            if row["code"] == primary:
                by_year = d["years"]
            for t in d["terms"]:
                k = (t["cal_year"], t["semester"])
                m = merged.setdefault(k, {"cal_year": t["cal_year"], "semester": t["semester"],
                                          "end_date": t["end_date"], "counted": 0.0,
                                          "ended": t["ended"], "basis": t["basis"]})
                m["counted"] += t["counted"]
                # a term is only "actual" when it is actual for every fund in the pot
                if t["basis"] != m["basis"]:
                    m["basis"] = "mixed"
                m["ended"] = m["ended"] and t["ended"]
        terms = sorted(merged.values(), key=lambda x: x["end_date"])
        bal = award_total
        for t in terms:
            bal -= t["counted"]
            if bal < 0 and exhausted is None:
                exhausted = f"{t['semester']} {t['cal_year']}"
                exhausted_date = t["end_date"]
            curve.append({"year": t["cal_year"], "semester": t["semester"],
                          "label": f"{t['semester'][:2]} {str(t['cal_year'])[2:]}",
                          "outflow": round(t["counted"], 2), "balance": round(bal, 2),
                          "basis": t["basis"], "ended": t["ended"]})

    per_grant = []
    for row in rows("SELECT id, code, name, status, starting_balance FROM grants "
                    "WHERE " + spendable_sql() + " ORDER BY starting_balance DESC"):
        d = grant_by_year(row["id"])
        award = d["award"]["total"]
        spent = sum(t["counted"] for t in d["terms"] if t["ended"])
        committed = sum(t["counted"] for t in d["terms"] if not t["ended"])
        bal, gone = award, None
        for t in sorted(d["terms"], key=lambda x: x["end_date"]):
            bal -= t["counted"]
            if bal < 0 and gone is None:
                gone = f"{t['semester']} {t['cal_year']}"
        per_grant.append({"code": row["code"], "name": row["name"], "status": row["status"],
                          "starting_balance": award,
                          "spent_total": round(spent, 2),
                          "balance_now": round(award - spent, 2),
                          "committed_future": round(committed, 2),
                          "exhausted": gone,
                          "is_primary": row["code"] == primary,
                          "tracked": row["code"] in tracked})

    import runway as R
    W = R.Runway(DB)
    tracked_names = [r["name"] for r in picked]
    return {"primary": dict(g) if g else None,
            "tracked": tracked,
            "tracked_names": tracked_names,
            "tracked_label": (tracked_names[0] if len(tracked_names) == 1
                              else (" + ".join(tracked_names) if len(tracked_names) <= 3
                                    else f"{len(tracked_names)} funds")) or None,
            "award_total": round(award_total or 0, 2),
            "pooled": curve, "years": by_year, "terms": terms,
            "exhausted": exhausted, "exhausted_date": exhausted_date, "mode": mode,
            "today": str(__import__("datetime").date.today()),
            "grants": per_grant,
            # Deliberately cleared, NOT merely empty. A fresh install has no assignments
            # because nothing has been entered; telling that user their assignments are
            # "being ignored" and offering to restore 160 of them is nonsense.
            "assignments_cleared": (one("SELECT COUNT(*) n FROM effort")["n"] == 0
                                    and bool((load_json("effort_overrides.json") or {})
                                             .get("clear_sheet_assignments"))),
            "unfunded": [dict(r) for r in W.unfunded_effort()],
            "pools": rows("""SELECT code, name, kind, total_person_months, used_person_months,
                                    remaining_person_months, dollars_charged, assignments
                             FROM v_pool_usage ORDER BY total_person_months IS NULL, name"""),
            "coverage": [dict(r) for r in W.people_coverage()]}


def source_limits():
    """For each funding source, the term at which cumulative commitments outrun it.

    Both kinds of source are walked the same way and differ only in what is being
    counted: a dollar award accumulates spend against the award, a person-month source
    accumulates MONTHS against the months granted. Walking chronologically means a cell
    is judged against everything already committed on that source before it, not just
    against its own size.
    """
    out = {}
    for row in rows("SELECT id, code, name, status, unit, total_person_months "
                    "FROM grants WHERE " + status_sql()):
        run, breach, at = 0.0, None, None
        series = []

        if row["unit"] == "person_months":
            cap = row["total_person_months"]
            tol = 0.001
            steps = [(e["cal_year"], e["semester"], e["pm"] or 0) for e in rows(
                """SELECT cal_year, semester, SUM(pm_salary) pm FROM effort
                   WHERE grant_id=? GROUP BY cal_year, semester
                   ORDER BY cal_year, """ + SPAN.sql_order("semester"),
                (row["id"],))]
        else:
            d = grant_by_year(row["id"])
            cap = d["award"]["total"] or 0
            tol = 0.5
            steps = [(t["cal_year"], t["semester"], t["counted"])
                     for t in sorted(d["terms"], key=lambda x: x["end_date"])]

        for year, sem, amt in steps:
            run += amt
            series.append({"key": pkey(year, sem), "cumulative": round(run, 2)})
            if cap and run > cap + tol and breach is None:
                breach = pkey(year, sem)
                at = {"label": f"{sem} {year}", "cumulative": round(run, 2)}

        out[row["code"]] = {
            "kind": "pool" if row["unit"] == "person_months" else "grant",
            "name": row["name"],
            "unit": "mo" if row["unit"] == "person_months" else "$",
            # an uncapped source has no limit to breach, and says so rather than
            # reporting a capacity of zero that everything instantly exceeds
            "capacity": None if cap is None else round(cap, 2),
            "breach_key": breach, "breach": at,
            "committed_total": round(run, 2), "series": series}
    return out


def effort_spans():
    """Every funding run currently in force, with the semesters it reaches.

    Read from the database rather than from the settings file, so a run reports the
    semesters it ACTUALLY holds - a semester that was edited on its own has detached and
    no longer follows the run, and the grid has to show that honestly.
    """
    out = {}
    for r in rows("""SELECT e.span_id, e.person_id, p.display_name, e.covers, e.category,
                            COALESCE(g.code, e.grant_code_raw) code, g.name src_name,
                            e.cal_year, e.semester, e.start_date, e.end_date,
                            e.pm_salary, e.pm_supplies, e.salary_fringe
                     FROM effort e
                     JOIN people p ON p.id = e.person_id
                     LEFT JOIN grants g ON g.id = e.grant_id
                     WHERE e.span_id IS NOT NULL
                     ORDER BY e.span_id, e.cal_year, """ + SPAN.sql_order("e.semester")):
        sp = out.setdefault(r["span_id"], {
            "id": r["span_id"], "person": r["display_name"], "person_id": r["person_id"],
            "grant_code": r["code"], "source_name": r["src_name"],
            "covers": r["covers"], "category": r["category"],
            "terms": [], "months": 0.0, "dollars": 0.0})
        sp["terms"].append({"cal_year": r["cal_year"], "semester": r["semester"],
                            "key": pkey(r["cal_year"], r["semester"]),
                            "start_date": r["start_date"], "end_date": r["end_date"],
                            "pm_salary": r["pm_salary"], "pm_supplies": r["pm_supplies"]})
        sp["months"] += max(r["pm_salary"] or 0, r["pm_supplies"] or 0)
        sp["dollars"] += r["salary_fringe"] or 0

    cfg_by_id = {x.get("id"): x for x in (load_json("effort_overrides.json").get("spans") or [])}
    for sid, sp in out.items():
        sp["months"] = round(sp["months"], 4)
        sp["dollars"] = round(sp["dollars"], 2)
        src = cfg_by_id.get(sid) or {}
        # The authored dates are what the user typed; the terms are what survived. When a
        # middle semester has detached, the two disagree, and that disagreement is the
        # thing worth showing.
        sp["start_date"] = src.get("start_date") or (sp["terms"][0]["start_date"] if sp["terms"] else None)
        sp["end_date"] = src.get("end_date") or (sp["terms"][-1]["end_date"] if sp["terms"] else None)
        sp["note"] = src.get("note")
        held = {t["key"] for t in sp["terms"]}
        expected = [SPAN.pkey_of(x) for x in SPAN.expand(sp["start_date"], sp["end_date"])] \
            if sp["start_date"] else []
        sp["detached"] = [k for k in expected if k not in held]
    return sorted(out.values(), key=lambda x: (x["person"], x["start_date"] or ""))


def api_calendar():
    """The calendar, plus what the app would look like under it."""
    cal = SPAN.as_dict()
    cal["current_fiscal_year"] = current_fiscal_year()
    a, b = SPAN.fy_bounds(cal["current_fiscal_year"])
    cal["current_fy_bounds"] = [str(a), str(b)]
    cal["fy_label"] = SPAN.fy_label(cal["current_fiscal_year"])
    # what each term is worth per fiscal year under the current settings - the figure
    # that actually moves when the fiscal-year start is changed
    y = _dt.date.today().year
    cal["example_year"] = y
    cal["example"] = [{
        "semester": t["name"],
        "window": [str(SPAN.term_window(y, t["name"])[0]), str(SPAN.term_window(y, t["name"])[1])],
        "fy_months": [{"fy": fy, "fy_label": SPAN.fy_label(fy), "months": mo}
                      for fy, mo in SPAN.fy_months(y, t["name"])],
    } for t in cal["terms"]]
    # how much is riding on it, so a change is made with its blast radius in view
    cal["in_use"] = {
        "effort_rows": one("SELECT COUNT(*) n FROM effort")["n"],
        "salary_years": one("SELECT COUNT(*) n FROM person_salary")["n"],
        "transactions": one("SELECT COUNT(*) n FROM transactions "
                            "WHERE cal_year IS NOT NULL")["n"],
        "terms_used": [dict(r) for r in rows(
            "SELECT semester, COUNT(*) n FROM effort GROUP BY semester ORDER BY n DESC")],
    }
    return cal


def write_calendar(body):
    """Save the calendar. Refuses one that cannot describe a year.

    A calendar with a gap, an overlap or a term running past 31 December would put dates
    in no term at all, or in two - and every figure in the app is keyed on the term a
    date falls in. Better to refuse the save than to accept it and quietly mis-file
    everything from then on.
    """
    terms_in = body.get("terms")
    if not isinstance(terms_in, list) or not terms_in:
        return {"error": "a calendar needs at least one term"}

    cleaned = []
    for t in terms_in:
        name = (t.get("name") or "").strip()
        if not name:
            return {"error": "every term needs a name"}
        entry = {"name": name,
                 "start": (t.get("start") or "").strip(),
                 "end": (t.get("end") or "").strip(),
                 "months": float(t.get("months") or 0)}
        for k in ("start", "end"):
            if not re.fullmatch(r"\d{2}-\d{2}", entry[k] or ""):
                return {"error": f"{name}: {k} must be MM-DD, not {entry[k]!r}"}
            m, d = (int(x) for x in entry[k].split("-"))
            try:
                _dt.date(2001, m, d)          # 2001 is not a leap year on purpose
            except ValueError:
                return {"error": f"{name}: {entry[k]} is not a date "
                                 f"(29 February cannot be a term boundary)"}
        if t.get("fy_split"):
            try:
                entry["fy_split"] = [float(x) for x in t["fy_split"]][:2]
            except (TypeError, ValueError):
                return {"error": f"{name}: the fiscal-year split must be two numbers"}
        cleaned.append(entry)

    fy_in = body.get("fiscal_year") or {}
    try:
        fy = {"start_month": int(fy_in.get("start_month", 7)),
              "start_day": int(fy_in.get("start_day", 1)),
              "named_for": "start" if fy_in.get("named_for") == "start" else "end"}
    except (TypeError, ValueError):
        return {"error": "the fiscal-year start must be a month and a day"}

    candidate = SPAN._normalise({"terms": cleaned, "fiscal_year": fy})
    problems = SPAN.problems(candidate)
    if problems:
        return {"error": "this calendar cannot describe a year: " + "; ".join(problems),
                "problems": problems}

    cfg = load_json("calendar.json") or {}
    cfg["terms"] = cleaned
    cfg["fiscal_year"] = fy
    save_json("calendar.json", cfg)
    SPAN.reload()

    warn = SPAN.warnings()
    note = (f"{len(cleaned)} terms, {SPAN.year_months():g} months a year · fiscal year "
            f"starts {fy['start_month']}/{fy['start_day']}, named for the year it {fy['named_for']}s")
    if warn:
        note += " · " + warn[0]
    # The database is a pure function of the settings, and the calendar is now one of
    # them: a term boundary that moved changes which term a date falls in, so the import
    # has to run again for anything derived from a date to agree with the new calendar.
    out = do_reimport()
    return out | {"ok": True, "persisted_to": "etl/calendar.json",
                  "warnings": warn, "saved_note": note}


def _vendor_matcher():
    """Turn the audit's vendor aliases into a lookup from any spelling to one name.

    Reused rather than rebuilt: the statements call Twist "Twist Bioscience Corp" and IDT
    "Integrated DNA Technologies Inc", and that translation is already maintained in
    etl/audit.json for the audit. One table means adding an alias fixes both at once.
    """
    out = {}
    for canon, spellings in ((load_json("audit.json") or {}).get("vendor_aliases") or {}).items():
        if canon.startswith("_"):
            continue
        out[canon.strip().lower()] = canon
        for sp in (spellings or []):
            out[str(sp).strip().lower()] = canon
    return out


def _canon_vendor(name, table=None):
    t = table if table is not None else _vendor_matcher()
    n = (name or "").strip().lower()
    return t.get(n, n)


def _same_vendor(supplier, vendor, want, table):
    """Is this statement supplier the PO's vendor?

    The alias table first, since that is maintained and exact. Failing that, fall back to
    one name being a prefix of the other - "Twist" against "Twist Bioscience Corp" - which
    is the shape a shortened vendor name takes. Deliberately a PREFIX and not a substring:
    "NEB" must not swallow "Nebraska Scientific", and a bare containment test would.
    """
    sup_canon = _canon_vendor(supplier, table)
    if sup_canon == want:
        return True
    a = (supplier or "").strip().lower()
    b = (vendor or "").strip().lower()
    if len(b) < 3:
        return False
    for x, y in ((a, b), (sup_canon, b), (a, want), (sup_canon, want)):
        if x and y and (x.startswith(y) or y.startswith(x)):
            return True
    return False


# A blanket PO has two sides in the order log, told apart by category: lines in
# PO_CATEGORY put money ON the PO, every other line carrying the number draws it down.
# PO_LEDGER is which ledgers count - `mirror` is the grants workbook's own copy of the
# same spending and including it would count every draw twice.
PO_CATEGORY = "Purchase Order"
PO_LEDGER = "('canonical','vendor_detail')"


def api_pos():
    """Blanket purchase orders, with what is left on each.

    Both sides of a PO now come from the order log, because every line in it carries the
    PO number. What separates them is the CATEGORY:

    AUTHORISED is the encumbrance. Setting a PO up and topping it up are logged as lines
    in the `Purchase Order` category carrying its number, so the ceiling is their sum. A
    top-up agreed by phone or email never lands there, so money can also be added by hand;
    that is ADDED on top of the base ceiling rather than replacing it.

    CHARGED is what has been drawn against it: every OTHER line carrying the number, from
    the vendor tabs as well as New Orders. This is a real figure, not a guess.

    The university's statements are still matched by supplier and date, but only as a
    CROSS-CHECK now (`charged_estimate`) - what the university has billed against what the
    lab has ordered. It is no longer what `charged` reports.
    """
    vt = _vendor_matcher()
    ignore = {str(x).strip().lower() for x in
              ((load_json("blanket_pos.json") or {}).get("ignore_po_numbers") or [])}

    # every PO number the order log actually uses, with its top-ups
    seen = {}
    for r in rows("""SELECT t.po_number, t.vendor, COUNT(*) n, ROUND(SUM(t.total),2) amount,
                            MIN(t.date_ordered) first, MAX(t.date_ordered) last,
                            COUNT(DISTINCT COALESCE(g.code,'?')) funds,
                            MIN(COALESCE(g.code,'')) fund
                     FROM transactions t LEFT JOIN grants g ON g.id = t.grant_id
                     WHERE t.ledger_role='canonical' AND t.po_number IS NOT NULL
                       AND TRIM(t.po_number) <> ''
                     GROUP BY t.po_number"""):
        seen[r["po_number"].strip()] = dict(r)

    defined = rows("""SELECT po_number, vendor, grant_code, opened, expires,
                             limit_override, charged_override, status, category, notes, source
                      FROM blanket_pos ORDER BY status, po_number""")

    out = []
    for po in defined:
        num = po["po_number"]
        log = seen.get(num) or {}
        vendor = po["vendor"] or log.get("vendor")
        fund = po["grant_code"] or (log.get("fund") or None)

        # The encumbrance: `Purchase Order` lines only. Before the order log carried a
        # category this had to take every line on the number, which happened to be right
        # only because the draws sat on vendor tabs the query did not reach.
        topups = rows(f"""SELECT t.order_no, t.item, t.date_ordered, ROUND(t.total,2) amount,
                                COALESCE(g.code,'') fund
                         FROM transactions t LEFT JOIN grants g ON g.id = t.grant_id
                         WHERE t.po_number = ? AND t.ledger_role IN {PO_LEDGER}
                           AND t.category = '{PO_CATEGORY}'
                         ORDER BY t.date_ordered""", (num,))
        from_log = round(sum(x["amount"] or 0 for x in topups), 2)

        # What has been drawn against it: every other line carrying the number. New Orders
        # and the vendor tabs both reach here; `mirror` is the grants workbook's separate
        # ledger and would count the same spending twice.
        draws = rows(f"""SELECT t.order_no, t.item, t.vendor, t.date_ordered,
                                ROUND(t.total,2) amount, COALESCE(g.code,'') fund, t.source
                         FROM transactions t LEFT JOIN grants g ON g.id = t.grant_id
                         WHERE t.po_number = ? AND t.ledger_role IN {PO_LEDGER}
                           AND (t.category IS NULL OR t.category <> '{PO_CATEGORY}')
                         ORDER BY t.date_ordered""", (num,))
        charged_log = round(sum(x["amount"] or 0 for x in draws), 2)

        # Draws that landed on a fund other than the one the PO is filed under. The money
        # is still spent, but it is coming off a different grant than this PO's remaining
        # balance implies - so the balance is not what it looks like.
        offfund = {}
        for x in draws:
            f = (x["fund"] or "").strip()
            if fund and f and f != fund:
                e = offfund.setdefault(f, {"fund": f, "n": 0, "amount": 0.0})
                e["n"] += 1
                e["amount"] = round(e["amount"] + (x["amount"] or 0), 2)
        off_funds = sorted(offfund.values(), key=lambda e: -e["amount"])
        off_amount = round(sum(e["amount"] for e in off_funds), 2)
        base = po["limit_override"] if po["limit_override"] is not None else from_log
        # Money added by hand sits ON TOP of the base ceiling, so it composes with both a
        # ceiling the order log implies and one entered by hand.
        added_rows = [dict(i) for i in rows(
            "SELECT seq, dated, amount, note FROM po_increases WHERE po_number=? "
            "ORDER BY dated IS NULL, dated, seq", (num,))]
        for i in added_rows:
            i["clashes_with"] = _po_money_clash(num, i)
        added = round(sum(i["amount"] or 0 for i in added_rows), 2)
        authorised = round((base or 0) + added, 2)

        # the estimate: this supplier, this fund, inside the window
        want = _canon_vendor(vendor, vt)
        lo = po["opened"] or (log.get("first") or None)
        hi = po["expires"] or None
        matched, charged_est = [], 0.0
        supplier_seen = False
        if want:
            for c in rows("""SELECT supplier, item_date, ROUND(amount,2) amount, exp_type,
                                    COALESCE(g.code,ac.project_number) fund
                             FROM admin_charges ac LEFT JOIN grants g ON g.id = ac.grant_id
                             WHERE ac.reclass = 0 AND ac.kind='nonsalary'
                               AND ac.supplier IS NOT NULL"""):
                if not _same_vendor(c["supplier"], vendor, want, vt):
                    continue
                supplier_seen = True
                if fund and c["fund"] and c["fund"] != fund:
                    continue
                d = c["item_date"] or ""
                if lo and d and d < lo:
                    continue
                if hi and d and d > hi:
                    continue
                matched.append(dict(c))
                charged_est += c["amount"] or 0
        charged_est = round(charged_est, 2)
        charged = po["charged_override"] if po["charged_override"] is not None else charged_log
        remaining = round((authorised or 0) - (charged or 0), 2)

        out.append({
            "po_number": num, "vendor": vendor, "grant_code": fund,
            "opened": po["opened"] or (log.get("first") or None),
            "expires": po["expires"], "status": po["status"], "notes": po["notes"],
            "category": po["category"],
            # what the draws imply, so the form can offer it when nothing is set
            "category_inferred": (max(
                ((c["category"], c["amt"]) for c in rows(
                    f"""SELECT t.category category, SUM(t.total) amt FROM transactions t
                        WHERE t.po_number=? AND t.ledger_role IN {PO_LEDGER}
                          AND t.category IS NOT NULL AND t.category <> ?
                        GROUP BY t.category""", (num, PO_CATEGORY))),
                key=lambda x: x[1], default=(None, 0))[0]),
            "authorised": round(authorised or 0, 2),
            "authorised_from_log": from_log,
            "authorised_base": round(base or 0, 2),
            "limit_override": po["limit_override"],
            "added": added,
            "increases": added_rows,
            # an addition the order log looks to carry too: the ceiling may count it twice
            "money_clashes": sum(1 for i in added_rows if i["clashes_with"]),
            "charged": round(charged or 0, 2),
            "charged_from_log": charged_log,
            "charged_source": "entered" if po["charged_override"] is not None else "order log",
            "draws": [dict(x) for x in draws],
            "draw_count": len(draws),
            # charges on this PO that hit a different grant than it is filed under
            "off_fund": off_funds,
            "off_fund_amount": off_amount,
            # the university's statements, matched by supplier and date. A CROSS-CHECK
            # against what the lab logged, not the figure `charged` reports.
            "charged_estimate": charged_est,
            "charged_override": po["charged_override"],
            "remaining": remaining,
            "used_pct": round(100.0 * (charged or 0) / authorised, 1) if authorised else None,
            "topups": [dict(t) for t in topups],
            "topup_count": len(topups),
            "matched_charges": len(matched),
            # $0 estimated can mean "nothing was billed" or "the vendor name matches
            # nothing in the statements". Those are opposite facts and must not look alike.
            "vendor_unmatched": bool(vendor and not supplier_seen),
            "matched": sorted(matched, key=lambda c: c["item_date"] or "")[-25:],
            "last_topup": (topups[-1]["date_ordered"] if topups else None),
            "funds_on_log": log.get("funds") or 0,
        })

    # PO numbers the order log uses that have not been declared - offered, not assumed
    known = {p["po_number"] for p in defined}
    suggestions = []
    for num, r in sorted(seen.items(), key=lambda kv: -(kv[1]["amount"] or 0)):
        if num in known or num.strip().lower() in ignore:
            continue
        span = 0
        if r["first"] and r["last"]:
            span = (SPAN.parse_iso(r["last"]) - SPAN.parse_iso(r["first"])).days \
                if SPAN.parse_iso(r["first"]) and SPAN.parse_iso(r["last"]) else 0
        suggestions.append({
            "po_number": num, "vendor": r["vendor"], "orders": r["n"],
            "amount": r["amount"], "first": r["first"], "last": r["last"],
            "days": span, "fund": r["fund"] or None, "funds": r["funds"],
            # what a blanket PO looks like: one vendor, topped up more than once, over months
            "looks_blanket": bool(r["n"] > 1 and span > 60 and r["funds"] == 1),
        })

    return {"pos": out,
            "suggestions": suggestions,
            "ignored": sorted(ignore),
            "grants": rows("SELECT code, name FROM grants WHERE " + spendable_sql()
                           + " ORDER BY name"),
            "vendors": [r["vendor"] for r in rows(
                "SELECT DISTINCT vendor FROM transactions WHERE vendor IS NOT NULL "
                "AND TRIM(vendor)<>'' ORDER BY vendor")],
            "categories": [r["name"] for r in rows(
                "SELECT name FROM categories WHERE kind <> 'personnel' ORDER BY name")],
            "has_statements": one("SELECT COUNT(*) n FROM admin_charges")["n"] > 0,
            "totals": {
                "count": len(out),
                "open": sum(1 for p in out if p["status"] == "open"),
                "authorised": round(sum(p["authorised"] for p in out), 2),
                "added": round(sum(p["added"] for p in out), 2),
                "charged": round(sum(p["charged"] for p in out), 2),
                "remaining": round(sum(p["remaining"] for p in out), 2),
                "money_clashes": sum(p["money_clashes"] for p in out),
            }}


def api_people():
    ppl = rows("""SELECT id, display_name, netid, role, status, notes, start_date, end_date FROM people
                  ORDER BY CASE role WHEN 'pi' THEN 0 WHEN 'postdoc' THEN 1 WHEN 'grad' THEN 2
                                     WHEN 'staff' THEN 3 WHEN 'tbh' THEN 4 ELSE 5 END, display_name""")
    eff = rows("""SELECT e.person_id, e.cal_year, e.semester, e.fund_slot, e.category, e.covers,
                         COALESCE(g.code, e.grant_code_raw) src, g.name grant_name, g.status grant_status,
                         g.unit src_unit, g.covers_fringe src_covers_fringe,
                         e.pm_salary, e.pm_supplies, e.salary_fringe,
                         e.start_date, e.end_date, e.span_id
                  FROM effort e LEFT JOIN grants g ON g.id=e.grant_id
                  ORDER BY e.cal_year, e.semester, e.fund_slot""")
    ks = {pkey(e["cal_year"], e["semester"]) for e in eff}
    ks |= {pkey(r["cal_year"], r["semester"])
           for r in rows("SELECT DISTINCT cal_year, semester FROM salary_profile")}
    if not ks:
        ks = {pkey(y, s) for y in range(2025, 2031) for s in SEMS()}
    ks = sorted(ks)
    return {"people": ppl, "effort": eff,
            # Deliberately cleared, NOT merely empty. A fresh install has no assignments
            # because nothing has been entered; telling that user their assignments are
            # "being ignored" and offering to restore 160 of them is nonsense.
            "assignments_cleared": (one("SELECT COUNT(*) n FROM effort")["n"] == 0
                                    and bool((load_json("effort_overrides.json") or {})
                                             .get("clear_sheet_assignments"))),
            "periods": [{"k": k, "year": k // 10, "semester": SEMS()[k % 10],
                         "label": f"{SEMS()[k % 10][:2]} {str(k // 10)[2:]}"} for k in ks],
            # One list, because there is one kind of thing. `unit` says what a source is
            # measured in and `covers_fringe` whether a month charged to it carries fringe;
            # the picker reads both rather than there being two pickers.
            "grant_options": rows("""SELECT g.code, g.name, g.status, g.unit, g.kind,
                                            g.covers_fringe, g.total_person_months,
                                            u.used_person_months, u.remaining_person_months
                                     FROM grants g
                                     LEFT JOIN v_pool_usage u ON u.code = g.code
                                     ORDER BY g.unit, g.status, g.name"""),
            "spans": effort_spans(),
            "salary_categories": [r["name"] for r in rows(
                "SELECT name FROM categories WHERE kind='personnel' "
                "ORDER BY name<>'Salaries & Fringe', name")] or ["Salaries & Fringe"],
            "salaries": salary_series(),
            # One row per rate change, so the editor can show a year that holds a raise
            # as the two rates it actually is. salary_series stays one row per year.
            "salary_rates": rows("""SELECT person_id, display_name, fiscal_year, effective_from,
                                           base_salary, fringe_rate, apply_fringe,
                                           tuition_rate, apply_tuition
                                    FROM v_person_rate
                                    ORDER BY display_name, fiscal_year, effective_from"""),
            "salary_config": (load_json("salaries.json").get("people") or {}),
            "rate_defaults": (load_json("salaries.json").get("defaults") or {}),
            "cell_flags": rows("SELECT person_id, cal_year, semester, ignore_warning "
                               "FROM cell_flags WHERE ignore_warning=1"),
            "source_limits": source_limits(),
            "current_fiscal_year": current_fiscal_year(),
            "spend_by_person": rows("""SELECT p.display_name, COUNT(*) n, ROUND(SUM(t.total),2) amount
                  FROM transactions t JOIN people p ON p.id=t.person_id
                  WHERE t.ledger_role='canonical' GROUP BY p.id ORDER BY amount DESC""")}


def api_grant(code, year_basis="fiscal"):
    g = one("SELECT * FROM grants WHERE code=?", (code,))
    if not g:
        return {"error": "not found"}
    gid = g["id"]
    return {
        "grant": g,
        # who is paid from this source, and how much time each holds. The dollar tiles
        # mean nothing for a source awarded in months; this is what does.
        "effort_people": rows("""SELECT p.display_name, ROUND(SUM(e.pm_salary),3) pm,
                                        ROUND(SUM(e.salary_fringe),2) amount, COUNT(*) terms
                                 FROM effort e JOIN people p ON p.id = e.person_id
                                 WHERE e.grant_id = ? AND (e.pm_salary > 0 OR e.salary_fringe > 0)
                                 GROUP BY p.id ORDER BY pm DESC""", (gid,)),
        "by_category": rows("""SELECT category, COUNT(*) n, ROUND(SUM(total),2) amount FROM transactions
              WHERE grant_id=? AND ledger_role='canonical' GROUP BY category ORDER BY amount DESC""", (gid,)),
        "by_period": rows("""SELECT cal_year, semester, ROUND(SUM(total),2) amount FROM transactions
              WHERE grant_id=? AND ledger_role='canonical' AND cal_year IS NOT NULL
              GROUP BY cal_year, semester ORDER BY cal_year, semester""", (gid,)),
        "budgets": rows("""SELECT gy.period_no, gy.label, b.category, b.amount FROM budgets b
              JOIN grant_years gy ON gy.id=b.grant_year_id WHERE gy.grant_id=?
              ORDER BY gy.period_no, b.amount DESC""", (gid,)),
        "people": rows("""SELECT p.display_name, p.role, e.cal_year, e.semester, e.category,
                                 e.pm_salary, e.salary_fringe
              FROM effort e JOIN people p ON p.id=e.person_id WHERE e.grant_id=?
              AND (e.pm_salary>0 OR e.salary_fringe>0) ORDER BY e.cal_year, e.semester""", (gid,)),
        "travel": rows("""SELECT tr.trip, tr.location, tr.start_date, tr.total, p.display_name
              FROM travel tr LEFT JOIN people p ON p.id=tr.person_id WHERE tr.grant_id=?
              ORDER BY tr.start_date DESC""", (gid,)),
        "by_year": grant_by_year(gid, group_by=year_basis),
        "by_year_calendar": grant_by_year(gid, group_by="calendar"),
        "recent": rows("""SELECT t.order_no, t.item, t.vendor, t.total, t.category, t.date_ordered,
                                 p.display_name requestor
              FROM transactions t LEFT JOIN people p ON p.id=t.person_id
              WHERE t.grant_id=? AND t.ledger_role='canonical'
              ORDER BY t.date_ordered DESC NULLS LAST LIMIT 60""", (gid,)),
    }


def api_orders(q="", limit=300):
    where = "t.ledger_role='canonical'"
    args = []
    if q:
        where += " AND (t.item LIKE ? OR t.vendor LIKE ? OR t.po_number LIKE ? OR g.code LIKE ?)"
        args += [f"%{q}%"] * 4
    return {"rows": rows(f"""SELECT t.order_no, t.item, t.vendor, t.category, t.quantity, t.unit_price,
                    t.total, t.date_ordered, t.po_number, t.source, g.code grant_code, p.display_name requestor
             FROM transactions t LEFT JOIN grants g ON g.id=t.grant_id
             LEFT JOIN people p ON p.id=t.person_id
             WHERE {where} ORDER BY t.date_ordered DESC NULLS LAST LIMIT ?""", args + [limit]),
            "vendor_detail": rows("""SELECT source, COUNT(*) n, ROUND(SUM(total),2) amount
             FROM transactions WHERE ledger_role='vendor_detail' GROUP BY source ORDER BY amount DESC"""),
}


def api_supplies():
    """Every spendable category with its projection rate, alongside what has actually
    been spent on it - so a rate can be set against real history rather than guessed."""
    supply_months = one("SELECT COALESCE(SUM(pm_supplies),0) m FROM effort")["m"] or 0
    cats = rows("""
        SELECT c.name, c.kind,
               COALESCE(sr.per_person_month, 0) AS per_person_month,
               COALESCE(sr.per_year_flat, 0)    AS per_year_flat,
               sr.restricted_to                 AS restricted_to,
               COALESCE(sr.scope, 'grant')      AS scope,
               (SELECT COALESCE(SUM(t.total),0) FROM transactions t
                  WHERE t.category = c.name AND t.ledger_role='canonical') AS actual,
               (SELECT COUNT(*) FROM transactions t
                  WHERE t.category = c.name AND t.ledger_role='canonical') AS lines,
               (SELECT COUNT(*) FROM budgets b WHERE b.category = c.name) AS budget_lines
        FROM categories c
        LEFT JOIN supply_rates sr ON sr.category = c.name
        WHERE c.kind <> 'personnel'
        ORDER BY (COALESCE(sr.per_person_month,0) + COALESCE(sr.per_year_flat,0)) DESC,
                 actual DESC, c.name""")
    travel = one("SELECT COALESCE(SUM(total),0) t FROM travel")["t"] or 0
    for c in cats:
        if c["name"] == "Travel":
            c["actual"] = (c["actual"] or 0) + travel
        c["implied_per_month"] = round((c["actual"] or 0) / supply_months, 2) if supply_months else None
        c["projected"] = bool(c["per_person_month"] or c["per_year_flat"])
    # Realised rate: what a category actually cost per supply person-month. Only
    # periods that have ENDED are included - a term still running has partial spend
    # against a full complement of months, which would read artificially low.
    import datetime as _dt
    today = _dt.date.today()
    TERM_END = {"Spring": (5, 14), "Summer": (8, 14), "Fall": (12, 31)}

    def ended(y, sm):
        m, dd = TERM_END[sm]
        return _dt.date(y, m, dd) < today

    months = {}
    for r in rows("""SELECT cal_year, semester, ROUND(SUM(pm_supplies),2) m FROM effort
                     WHERE pm_supplies > 0 AND semester IN ('Spring','Summer','Fall')
                       AND cal_year IS NOT NULL GROUP BY cal_year, semester"""):
        if ended(r["cal_year"], r["semester"]):
            months[(r["cal_year"], r["semester"])] = r["m"]

    spend = {}
    for r in rows("""SELECT cal_year, semester, category, ROUND(SUM(total),2) amt
                     FROM transactions
                     WHERE ledger_role='canonical' AND cal_year IS NOT NULL
                       AND semester IN ('Spring','Summer','Fall') AND category IS NOT NULL
                     GROUP BY cal_year, semester, category"""):
        if ended(r["cal_year"], r["semester"]):
            spend[(r["cal_year"], r["semester"], r["category"])] = r["amt"]
    for r in rows("""SELECT cal_year, semester, ROUND(SUM(total),2) amt FROM travel
                     WHERE cal_year IS NOT NULL AND semester IN ('Spring','Summer','Fall')
                     GROUP BY cal_year, semester"""):
        if ended(r["cal_year"], r["semester"]):
            k = (r["cal_year"], r["semester"], "Travel")
            spend[k] = spend.get(k, 0) + r["amt"]

    sem_ord = {"Spring": 0, "Summer": 1, "Fall": 2}
    terms = sorted({k for k in months} | {(y, sm) for (y, sm, _) in spend},
                   key=lambda t: (t[0], sem_ord.get(t[1], 3)))
    term_list = [{"key": f"{y}-{sm}", "cal_year": y, "semester": sm,
                  "label": f"{sm[:2]} {str(y)[2:]}", "supply_months": months.get((y, sm), 0),
                  "in_overall": f"{y}-{sm}" not in set(
                      load_json("supply_rates.json").get("exclude_terms_from_overall") or [])}
                 for y, sm in terms]

    # the same figures aggregated to fiscal years, apportioning each term the usual way
    fy_months, fy_spend = {}, {}
    for (y, sm), m in months.items():
        for fy, part in fy_split(y, sm):
            fy_months[fy] = fy_months.get(fy, 0) + m * (part / sum(p for _, p in fy_split(y, sm)))
    for (y, sm, cat), amt in spend.items():
        tot = sum(p for _, p in fy_split(y, sm))
        for fy, part in fy_split(y, sm):
            fy_spend[(fy, cat)] = fy_spend.get((fy, cat), 0) + amt * (part / tot)
    fys = sorted(set(fy_months) | {fy for fy, _ in fy_spend})
    year_list = [{"key": str(fy), "fiscal_year": fy, "label": "FY" + str(fy)[2:],
                  "supply_months": round(fy_months.get(fy, 0), 2)} for fy in fys]

    _sr = load_json("supply_rates.json")
    excluded = set(_sr.get("exclude_from_rate_analysis") or [])
    # terms that are shown but do not feed the Overall average
    skip_terms = set(_sr.get("exclude_terms_from_overall") or [])
    kept = [(y, sm) for (y, sm) in terms if f"{y}-{sm}" not in skip_terms]
    kept_months = sum(months.get(t, 0) for t in kept)
    for c in cats:
        c["in_rate_analysis"] = c["name"] not in excluded

    realised, realised_year = {}, {}
    for c in cats:
        row = {}
        for y, sm in terms:
            amt = spend.get((y, sm, c["name"]), 0)
            m = months.get((y, sm), 0)
            row[f"{y}-{sm}"] = {"amount": round(amt, 2),
                                "rate": round(amt / m, 2) if m else None}
        realised[c["name"]] = row
        yrow = {}
        for fy in fys:
            amt = fy_spend.get((fy, c["name"]), 0)
            m = fy_months.get(fy, 0)
            yrow[str(fy)] = {"amount": round(amt, 2),
                             "rate": round(amt / m, 2) if m else None}
        realised_year[c["name"]] = yrow
        vals = [row[f"{y}-{sm}"]["rate"] for (y, sm) in kept if row[f"{y}-{sm}"]["rate"]]
        c["realised_mean"] = round(sum(vals) / len(vals), 2) if vals else None
        c["realised_max"] = round(max(vals), 2) if vals else None
        tot_amt = sum(row[f"{y}-{sm}"]["amount"] for (y, sm) in kept)
        c["realised_overall"] = round(tot_amt / kept_months, 2) if kept_months else None

    # a Total line across everything in the analysis, so the realised rate can be read
    # against the rate actually set
    inc = [c for c in cats if c["in_rate_analysis"]]
    tot_row, tot_year = {}, {}
    for y, sm in terms:
        amt = sum(spend.get((y, sm, c["name"]), 0) for c in inc)
        m = months.get((y, sm), 0)
        tot_row[f"{y}-{sm}"] = {"amount": round(amt, 2), "rate": round(amt / m, 2) if m else None}
    for fy in fys:
        amt = sum(fy_spend.get((fy, c["name"]), 0) for c in inc)
        m = fy_months.get(fy, 0)
        tot_year[str(fy)] = {"amount": round(amt, 2), "rate": round(amt / m, 2) if m else None}
    all_amt = sum(tot_row[f"{y}-{sm}"]["amount"] for (y, sm) in kept)
    all_m = kept_months
    total_line = {"name": "All supplies & services", "per_person_month":
                      round(sum(c["per_person_month"] for c in inc), 2),
                  "per_year_flat": round(sum(c["per_year_flat"] for c in inc), 2),
                  "realised_overall": round(all_amt / all_m, 2) if all_m else None,
                  "actual": round(all_amt, 2)}

    # ---------------------------------------------------------------- planning budget
    # What the whole lab should expect to spend on supplies in each fiscal year, driven
    # by the supply person-months assigned on the People tab and the rates set above.
    # Every rated category is in here, lab-wide ones (travel, computing, software)
    # included - a grant-scoped rate summed over every grant and a lab-scoped rate
    # applied to the lab's months come to the same thing at lab level.
    rated = [c for c in cats if c["per_person_month"] or c["per_year_flat"]]
    rate_sum = sum(c["per_person_month"] for c in rated)
    flat_sum = sum(c["per_year_flat"] for c in rated)

    plan_months = {}                              # every term, not only the ended ones
    for r in rows("""SELECT cal_year, semester, SUM(pm_supplies) m FROM effort
                     WHERE pm_supplies > 0 AND cal_year IS NOT NULL
                       AND semester IN ('Spring','Summer','Fall')
                     GROUP BY cal_year, semester"""):
        parts = fy_split(r["cal_year"], r["semester"])
        tot = sum(p for _, p in parts) or 1.0
        for fy, part in parts:
            plan_months[fy] = plan_months.get(fy, 0) + (r["m"] or 0) * (part / tot)

    # real charges land in the fiscal year of their own date. Only rated categories
    # count, so the comparison is like for like - equipment is reported separately.
    rated_names = {c["name"] for c in rated}
    spent_fy, off_budget, undated = {}, 0.0, 0.0
    cat_fy = {}                                   # (category, fy) -> [dollars, lines]
    for r in rows("""SELECT category, date_ordered, COALESCE(total,0) amt FROM transactions
                     WHERE ledger_role='canonical'"""):
        fy = fy_of_iso(r["date_ordered"])
        if fy is not None:
            e = cat_fy.setdefault((r["category"], fy), [0.0, 0])
            e[0] += r["amt"]
            e[1] += 1
        if r["category"] not in rated_names:
            off_budget += r["amt"]                # capital spend, never projected
            continue
        if fy is None:
            undated += r["amt"]
        else:
            spent_fy[fy] = spent_fy.get(fy, 0) + r["amt"]
    for r in rows("SELECT start_date, COALESCE(total,0) amt FROM travel"):
        fy = fy_of_iso(r["start_date"])
        if fy is not None:
            e = cat_fy.setdefault(("Travel", fy), [0.0, 0])
            e[0] += r["amt"]
            e[1] += 1
        if "Travel" not in rated_names:
            continue
        if fy is None:
            undated += r["amt"]
        else:
            spent_fy[fy] = spent_fy.get(fy, 0) + r["amt"]

    this_fy = current_fiscal_year()
    budget_years = []
    for fy in sorted(set(plan_months) | set(spent_fy)):
        m = round(plan_months.get(fy, 0), 2)
        by_cat = {c["name"]: round(m * c["per_person_month"], 2)
                  for c in rated if c["per_person_month"]}
        flat = 0.0
        if m > 0:
            for c in rated:
                if c["per_year_flat"]:
                    by_cat[c["name"]] = round(by_cat.get(c["name"], 0) + c["per_year_flat"], 2)
                    flat += c["per_year_flat"]
        total = round(m * rate_sum + flat, 2)
        sp = round(spent_fy.get(fy, 0), 2)
        budget_years.append({
            "fiscal_year": fy, "label": "FY" + str(fy)[2:],
            "span": f"Jul {fy-1} - Jun {fy}",
            "supply_months": m, "rate_total": round(rate_sum, 2), "flat": round(flat, 2),
            "budget": total, "spent": sp, "remaining": round(total - sp, 2),
            "used": round(sp / total, 4) if total else None,
            "state": "past" if fy < this_fy else ("current" if fy == this_fy else "future"),
            "by_category": by_cat})

    # per category, per fiscal year: what is budgeted and what has actually been charged.
    # Drives the fiscal-year columns on the rates table.
    fy_keys = sorted({y["fiscal_year"] for y in budget_years} | {fy for _, fy in cat_fy})
    by_fy_budget = {y["fiscal_year"]: (y["by_category"] or {}) for y in budget_years}
    for c in cats:
        c["fy"] = {}
        for fy in fy_keys:
            sp, ln = cat_fy.get((c["name"], fy), (0.0, 0))
            c["fy"][str(fy)] = {"budget": round(by_fy_budget.get(fy, {}).get(c["name"], 0), 2),
                                "spent": round(sp, 2), "lines": ln}

    budget = {"years": budget_years,
              "fy_options": [{"fiscal_year": fy, "label": "FY" + str(fy)[2:],
                              "span": f"Jul {fy-1} - Jun {fy}",
                              "state": "past" if fy < this_fy else
                                       ("current" if fy == this_fy else "future")}
                             for fy in fy_keys],
              "categories": [{"name": c["name"], "per_person_month": c["per_person_month"],
                              "per_year_flat": c["per_year_flat"],
                              "scope": c["scope"], "restricted_to": c["restricted_to"]}
                             for c in rated],
              "rate_total": round(rate_sum, 2), "flat_total": round(flat_sum, 2),
              "this_fy": this_fy,
              "grand_total": round(sum(y["budget"] for y in budget_years), 2),
              "off_budget": round(off_budget, 2), "undated": round(undated, 2),
              "off_budget_categories": sorted(
                  {c["name"] for c in cats if c["name"] not in rated_names and (c["actual"] or 0)})}

    return {"categories": cats,
            "budget": budget,
            "terms": term_list,
            "years": year_list,
            "excluded_from_analysis": sorted(excluded),
            "excluded_terms": sorted(skip_terms),
            "overall_months": round(kept_months, 2),
            "total_line": total_line,
            "realised_total": tot_row,
            "realised_total_year": tot_year,
            "realised": realised,
            "realised_year": realised_year,
            "as_of": str(today),
            "grants": rows("SELECT code, name FROM grants WHERE " + spendable_sql() + " ORDER BY name"),
            "supply_months_total": round(supply_months, 2),
            "per_person_month_total": round(sum(c["per_person_month"] for c in cats), 2),
            "per_year_flat_total": round(sum(c["per_year_flat"] for c in cats), 2)}


def api_analysis(basis="fiscal", year=None, grant="all"):
    """Spending by category against budget, for one year, overall or for one grant.

    Pace is measured in supply person-months rather than days: a year whose busy
    semester has not started yet should not be expected to have spent its share.
    """
    import datetime as _dt
    today = _dt.date.today()
    fiscal = basis != "calendar"

    def year_of_date(iso):
        return fy_of_iso(iso) if fiscal else (int(iso[:4]) if iso and len(iso) >= 4 else None)

    def parts_of(cal_year, semester):
        """(year, months) slices of a term under the chosen basis."""
        return fy_split(cal_year, semester) if fiscal else [(cal_year, SEM_MONTHS()[semester])]

    def slice_days(cal_year, semester, yr):
        """First and last calendar day of the part of a term inside year `yr`."""
        lo_md, hi_md = TERM_SPAN()[semester]
        lo, hi = f"{cal_year}-{lo_md}", f"{cal_year}-{hi_md}"
        if not fiscal or semester != "Summer":
            return lo, hi
        return (lo, f"{cal_year}-06-30") if yr == cal_year else (f"{cal_year}-07-01", hi)

    def elapsed_frac(lo, hi):
        """How much of a calendar span is behind us."""
        a = _dt.date.fromisoformat(lo)
        b = _dt.date.fromisoformat(hi)
        if today > b:
            return 1.0
        if today < a:
            return 0.0
        return ((today - a).days + 1) / ((b - a).days + 1)

    # ---- supply person-months in each year, and how many are already behind us
    months_tot, months_done = {}, {}
    for r in rows("""SELECT cal_year, semester, SUM(pm_supplies) m FROM effort
                     WHERE pm_supplies > 0 AND cal_year IS NOT NULL
                       AND semester IN ('Spring','Summer','Fall')
                     GROUP BY cal_year, semester"""):
        y, sm, m = r["cal_year"], r["semester"], r["m"] or 0
        whole = sum(p for _, p in parts_of(y, sm)) or 1.0
        for yr, part in parts_of(y, sm):
            share = m * (part / whole)
            months_tot[yr] = months_tot.get(yr, 0) + share
            lo, hi = slice_days(y, sm, yr)
            months_done[yr] = months_done.get(yr, 0) + share * elapsed_frac(lo, hi)

    # ---- real charges: category x year x grant
    # This tab counts spend only from the tabs listed in analysis_sources - the day-to-day
    # order log plus core-facility charges. Everything else in the app (runway, grant pages,
    # the supplies budget) still counts the whole canonical ledger, capital purchases and all.
    only = load_json("sources.json").get("analysis_sources") or []
    src_sql = ""
    src_args = []
    if only:
        src_sql = " AND t.source IN (%s)" % ",".join("?" for _ in only)
        src_args = list(only)
    spent = {}
    # Raising a blanket PO is logged as an order line, but it is not spending in a
    # category - it is money set aside to be spent later, against no budget of its own.
    # Left in, it stood as a `Purchase Order` row with a budget of zero and pulled the
    # total up with it. What it pays for is counted as it is actually drawn.
    # ...which is the second half of the same change. The draws against a blanket PO sit
    # on the vendor tabs, because that is where the vendor itemises them, so dropping the
    # encumbrance without picking them up would delete that spending from this tab rather
    # than move it. They come in under their own categories - DNA synthesis, sequencing -
    # which is where the budget for them lives. Only lines carrying a declared PO number
    # are taken; the rest of the vendor tabs stay out, as `analysis_sources` says.
    for r in rows(f"""SELECT t.category cat, t.date_ordered dt, COALESCE(t.total,0) amt,
                            COALESCE(g.code,'(unassigned)') code
                     FROM transactions t LEFT JOIN grants g ON g.id=t.grant_id
                     WHERE (t.category IS NULL OR t.category <> ?)
                       AND ( (t.ledger_role='canonical'{src_sql})
                             OR (t.ledger_role='vendor_detail' AND t.po_number IN
                                 (SELECT po_number FROM blanket_pos)) )""",
                  [PO_CATEGORY] + src_args):
        yr = year_of_date(r["dt"])
        if yr is None:
            continue
        k = (yr, r["code"], r["cat"] or "Other")
        e = spent.setdefault(k, [0.0, 0])
        e[0] += r["amt"]
        e[1] += 1
    for r in rows("""SELECT tr.start_date dt, COALESCE(tr.total,0) amt,
                            COALESCE(g.code,'(unassigned)') code
                     FROM travel tr LEFT JOIN grants g ON g.id=tr.grant_id"""):
        yr = year_of_date(r["dt"])
        if yr is None:
            continue
        e = spent.setdefault((yr, r["code"], "Travel"), [0.0, 0])
        e[0] += r["amt"]
        e[1] += 1

    # ---- budget: category x year x grant, straight from the projection engine
    glist = rows("SELECT id, code, name, status FROM grants WHERE " + spendable_sql() + " ORDER BY name")
    budget = {}
    for g in glist:
        for y in grant_by_year(g["id"], group_by=basis)["years"]:
            yr = y["fiscal_year"]
            for cat, amt in (y["by_category"] or {}).items():
                budget[(yr, g["code"], cat)] = budget.get((yr, g["code"], cat), 0) + amt

    years = sorted({y for y, _, _ in spent} | {y for y, _, _ in budget} | set(months_tot))
    this_year = current_fiscal_year() if fiscal else today.year
    if year is None or int(year) not in years:
        year = this_year if this_year in years else (years[-1] if years else this_year)
    year = int(year)

    def label(yr):
        return ("FY" + str(yr)[2:]) if fiscal else str(yr)

    def span(yr):
        return f"Jul {yr-1} - Jun {yr}" if fiscal else f"Jan - Dec {yr}"

    mt = months_tot.get(year, 0.0)
    md = min(months_done.get(year, 0.0), mt)
    pace = (md / mt) if mt else (1.0 if year < this_year else 0.0)
    lo = f"{year-1}-07-01" if fiscal else f"{year}-01-01"
    hi = f"{year}-06-30" if fiscal else f"{year}-12-31"
    day_frac = elapsed_frac(lo, hi)

    codes = [g["code"] for g in glist]
    seen_codes = {c for _, c, _ in spent} | {c for _, c, _ in budget}
    if grant not in ("all", None) and grant not in seen_codes:
        grant = "all"
    pick = codes + sorted(seen_codes - set(codes)) if grant == "all" else [grant]

    cats = [r["name"] for r in rows(
        "SELECT name FROM categories WHERE kind <> 'personnel' ORDER BY name")]
    for (_, _, c) in list(spent) + list(budget):
        if c not in cats:
            cats.append(c)

    # Money on an open PO is committed but not yet drawn, so it is not in `spent` here -
    # this tab counts a PO as it is drawn, not as it is raised. It is shown against the
    # budget it will land on. Only on the CURRENT year: an undrawn balance has no date, so
    # putting it against a year already closed would be inventing one.
    po_cat, po_grant = {}, {}
    if year == this_year:
        for r in po_outstanding_rows():
            if r["grant_code"] in pick:
                if r["category"]:
                    po_cat[r["category"]] = round(po_cat.get(r["category"], 0) + r["left"], 2)
                po_grant[r["grant_code"]] = round(po_grant.get(r["grant_code"], 0) + r["left"], 2)

    def line(cat, who):
        b = sum(budget.get((year, c, cat), 0) for c in who)
        s = sum(spent.get((year, c, cat), [0, 0])[0] for c in who)
        n = sum(spent.get((year, c, cat), [0, 0])[1] for c in who)
        exp = b * pace
        return {"category": cat, "budget": round(b, 2), "spent": round(s, 2),
                "lines": n, "expected": round(exp, 2),
                "variance": round(s - exp, 2), "remaining": round(b - s, 2),
                "pace": round(s / exp, 3) if exp > 0 else None,
                "po_committed": po_cat.get(cat, 0),
                "used": round(s / b, 3) if b > 0 else None}

    cat_rows = [line(c, pick) for c in cats]
    cat_rows = [r for r in cat_rows if r["budget"] or r["spent"] or r["po_committed"]]
    cat_rows.sort(key=lambda r: -max(r["budget"], r["spent"]))

    by_grant = []
    for code in codes + sorted(seen_codes - set(codes)):
        b = sum(budget.get((year, code, c), 0) for c in cats)
        s = sum(spent.get((year, code, c), [0, 0])[0] for c in cats)
        if not b and not s and not po_grant.get(code):
            continue
        exp = b * pace
        nm = next((g["name"] for g in glist if g["code"] == code), code)
        by_grant.append({"code": code, "name": nm, "budget": round(b, 2), "spent": round(s, 2),
                         "expected": round(exp, 2), "variance": round(s - exp, 2),
                         "remaining": round(b - s, 2),
                         "pace": round(s / exp, 3) if exp > 0 else None,
                         "po_committed": po_grant.get(code, 0),
                         "used": round(s / b, 3) if b > 0 else None})
    by_grant.sort(key=lambda r: -max(r["budget"], r["spent"]))

    counted = list(only)
    left_out = rows("""SELECT source, COUNT(*) n, ROUND(SUM(total),2) amount
                       FROM transactions WHERE ledger_role='canonical'""" +
                    (" AND source NOT IN (%s)" % ",".join("?" for _ in only) if only else " AND 0"),
                    list(only)) if only else []
    left_out = [r for r in left_out if r["n"]]

    tb = sum(r["budget"] for r in cat_rows)
    ts = sum(r["spent"] for r in cat_rows)
    return {"basis": "fiscal" if fiscal else "calendar",
            "year": year, "label": label(year), "span": span(year),
            "years": [{"year": y, "label": label(y),
                       "state": "past" if y < this_year else
                                ("current" if y == this_year else "future")} for y in years],
            "grant": grant,
            "grants": [{"code": g["code"], "name": g["name"]} for g in glist],
            "pace": round(pace, 4), "day_frac": round(day_frac, 4),
            "months_total": round(mt, 2), "months_done": round(md, 2),
            "state": "past" if year < this_year else
                     ("current" if year == this_year else "future"),
            "categories": cat_rows,
            "by_grant": by_grant,
            "counted_sources": counted,
            "excluded_sources": left_out,
            "totals": {"budget": round(tb, 2), "spent": round(ts, 2),
                       # the true figure, including any PO with nothing drawn against it
                       # yet - such a PO has no category to infer, so it reaches the total
                       # without reaching a category row. `po_uncategorised` says how much.
                       "po_committed": round(sum(po_grant.values()), 2),
                       "po_uncategorised": round(sum(po_grant.values())
                                                 - sum(r["po_committed"] for r in cat_rows), 2),
                       "expected": round(tb * pace, 2),
                       "variance": round(ts - tb * pace, 2),
                       "remaining": round(tb - ts, 2),
                       "pace": round(ts / (tb * pace), 3) if tb * pace > 0 else None,
                       "used": round(ts / tb, 3) if tb else None},
            "as_of": str(today)}


def _eq_service_years(it):
    """First and last fiscal year a contract runs. Year one is normally under warranty,
    so a contract defaults to starting the year after purchase."""
    start = it["service_start"] or ((it["purchase_year"] + 1) if it["purchase_year"] else None)
    return start, it["service_end"]


def api_equipment():
    """The equipment register and the service contracts riding on it."""
    this_fy = current_fiscal_year()
    items = [dict(r) for r in rows("""SELECT id, key, name, vendor, quantity, unit_price, price,
                                             purchase_year, purchase_semester, grant_code,
                                             service_on, service_rate, service_pct, service_start,
                                             service_end, note, source_row, added_in_app,
                                             origin, order_no, date_ordered
                                      FROM equipment ORDER BY service_on DESC, price DESC, name""")]
    assigns = {}
    for a in rows("SELECT equipment_id, fiscal_year, grant_code, amount FROM equipment_assignments"):
        assigns.setdefault((a["equipment_id"], a["fiscal_year"]), []).append(
            {"grant": a["grant_code"], "amount": round(a["amount"] or 0, 2)})

    yrs = {this_fy}
    for it in items:
        if it["purchase_year"]:
            yrs.add(it["purchase_year"])
        s, e = _eq_service_years(it)
        if it["service_on"] and s:
            yrs.add(s)
            yrs.add(e or (this_fy + 3))
    for (_, fy) in assigns:
        yrs.add(fy)
    lo, hi = min(yrs), max(max(yrs), this_fy + 3)
    fys = list(range(lo, hi + 1))

    grant_periods = {r["code"]: (r["start_date"], r["end_date"])
                     for r in rows("SELECT code, start_date, end_date FROM grants")}

    def in_award(code, fy):
        """Does a fiscal year fall inside that grant's award period?"""
        per = grant_periods.get(code)
        if not per:
            return True
        s, e = per
        if s and fy_of_iso(s) and fy < fy_of_iso(s):
            return False
        if e and fy_of_iso(e) and fy > fy_of_iso(e):
            return False
        return True

    total_value = 0.0
    due_by_fy, assigned_by_fy = {}, {}
    for it in items:
        total_value += it["price"] or 0
        s, e = _eq_service_years(it)
        it["service_from"] = s
        it["service_to"] = e
        it["years"] = {}
        for fy in fys:
            covered = bool(it["service_on"]) and s is not None and fy >= s and (e is None or fy <= e)
            due = round(it["service_rate"] or 0, 2) if covered else 0.0
            srcs = assigns.get((it["id"], fy), [])
            got = round(sum(x["amount"] for x in srcs), 2)
            bad = [x["grant"] for x in srcs if not in_award(x["grant"], fy)]
            it["years"][str(fy)] = {
                "due": due, "assigned": got, "sources": srcs,
                "short": round(due - got, 2),
                "state": ("none" if not covered and not srcs else
                          "extra" if not covered else
                          "unassigned" if got == 0 else
                          "ok" if abs(due - got) <= 1 else
                          "over" if got > due else "partial"),
                "outside_award": bad}
            due_by_fy[fy] = due_by_fy.get(fy, 0) + due
            assigned_by_fy[fy] = assigned_by_fy.get(fy, 0) + got
        it["annual"] = round(it["service_rate"] or 0, 2) if it["service_on"] else 0.0
        it["lifetime_service"] = round(sum(v["due"] for v in it["years"].values()), 2)

    by_grant = {}
    for a in rows("""SELECT grant_code, fiscal_year, SUM(amount) amt
                     FROM equipment_assignments GROUP BY grant_code, fiscal_year"""):
        by_grant.setdefault(a["grant_code"], {})[str(a["fiscal_year"])] = round(a["amt"] or 0, 2)

    on = [i for i in items if i["service_on"]]
    from_orders = [i for i in items if i["origin"] == "orders"]
    return {"items": items,
            "from_orders": {"count": len(from_orders),
                            "value": round(sum(i["price"] or 0 for i in from_orders), 2)},
            "years": [{"fiscal_year": fy, "label": "FY" + str(fy)[2:],
                       "state": "past" if fy < this_fy else
                                ("current" if fy == this_fy else "future"),
                       "due": round(due_by_fy.get(fy, 0), 2),
                       "assigned": round(assigned_by_fy.get(fy, 0), 2),
                       "short": round(due_by_fy.get(fy, 0) - assigned_by_fy.get(fy, 0), 2)}
                      for fy in fys],
            "this_fy": this_fy,
            "grants": rows("SELECT code, name, start_date, end_date FROM grants "
                           "WHERE " + spendable_sql() + " ORDER BY name"),
            "by_grant": by_grant,
            "totals": {"count": len(items), "value": round(total_value, 2),
                       "with_service": len(on),
                       "annual": round(sum(i["annual"] for i in on), 2),
                       "due_this_fy": round(due_by_fy.get(this_fy, 0), 2),
                       "assigned_this_fy": round(assigned_by_fy.get(this_fy, 0), 2),
                       "lifetime": round(sum(i["lifetime_service"] for i in items), 2)}}


def _eq_cfg():
    cfg = load_json("equipment.json")
    cfg.setdefault("items", {})
    cfg.setdefault("extra_items", [])
    cfg.setdefault("removed", [])
    return cfg


def _eq_push(key):
    """Re-derive one item's DB rows from the config, so the UI updates without a re-import."""
    cfg = _eq_cfg()
    o = cfg["items"].get(key) or {}
    sv = o.get("service") or {}
    with db() as cx:
        row = cx.execute("SELECT id, price FROM equipment WHERE key=?", (key,)).fetchone()
        if not row:
            return
        eid = row[0]
        price = o.get("price")
        if price is None:
            price = row[1]
        rate = float(sv.get("rate") or 0)
        pct = sv.get("pct")
        if pct:
            rate = round((price or 0) * float(pct), 2)
        cx.execute("""UPDATE equipment SET price=?, purchase_year=COALESCE(?,purchase_year),
                         quantity=COALESCE(?,quantity), unit_price=COALESCE(?,unit_price),
                         grant_code=COALESCE(?,grant_code), service_on=?, service_rate=?,
                         service_pct=?, service_start=?, service_end=?, note=?
                      WHERE id=?""",
                   (price, o.get("purchase_year"), o.get("quantity"), o.get("unit_price"),
                    o.get("grant"),
                    1 if sv.get("on") else 0, rate, (float(pct) if pct else None),
                    (int(sv["start"]) if sv.get("start") else None),
                    (int(sv["end"]) if sv.get("end") else None),
                    sv.get("note"), eid))
        cx.execute("DELETE FROM equipment_assignments WHERE equipment_id=?", (eid,))
        for fy, lst in (o.get("assignments") or {}).items():
            for a in (lst or []):
                if not a.get("grant"):
                    continue
                cx.execute("INSERT OR REPLACE INTO equipment_assignments"
                           "(equipment_id,fiscal_year,grant_code,amount) VALUES(?,?,?,?)",
                           (eid, int(fy), a["grant"], float(a.get("amount") or 0)))


def write_equipment(body):
    """Edit one piece of equipment: its price, purchase year, and its service contract."""
    key = body.get("key")
    if not key:
        return {"error": "which piece of equipment?"}
    cfg = _eq_cfg()
    e = cfg["items"].setdefault(key, {})
    for f in ("price", "quantity", "unit_price"):
        if f in body:
            e[f] = float(body[f]) if body[f] not in (None, "") else None
    if "purchase_year" in body:
        e["purchase_year"] = int(body["purchase_year"]) if body["purchase_year"] not in (None, "") else None
    if "grant" in body:
        e["grant"] = body["grant"] or None
    if "service" in body:
        sv = body["service"] or {}
        cur = e.setdefault("service", {})
        cur["on"] = bool(sv.get("on"))
        for f, cast in (("rate", float), ("pct", float), ("start", int), ("end", int)):
            if f in sv:
                cur[f] = cast(sv[f]) if sv[f] not in (None, "") else None
        if "note" in sv:
            cur["note"] = sv["note"] or None
    save_json("equipment.json", cfg)
    _eq_push(key)
    it = one("SELECT name, service_on, service_rate FROM equipment WHERE key=?", (key,))
    note = ""
    if it:
        note = (f"{it['name']}: contract {'on' if it['service_on'] else 'off'}"
                + (f" at ${it['service_rate']:,.0f}/yr" if it["service_on"] and it["service_rate"] else ""))
    return {"ok": True, "persisted_to": "etl/equipment.json", "saved_note": note}


def write_equipment_assign(body):
    """Who pays a contract in one fiscal year. The cell owns its whole list, so saving it
    replaces what was there - the same rule the People grid follows."""
    key = body.get("key")
    fy = body.get("fiscal_year")
    if not key or not fy:
        return {"error": "an item and a fiscal year are required"}
    cfg = _eq_cfg()
    e = cfg["items"].setdefault(key, {})
    a = e.setdefault("assignments", {})
    srcs = [{"grant": s.get("grant"), "amount": float(s.get("amount") or 0)}
            for s in (body.get("sources") or []) if s.get("grant")]
    if srcs:
        a[str(int(fy))] = srcs
    else:
        a.pop(str(int(fy)), None)
    if not a:
        e.pop("assignments", None)
    save_json("equipment.json", cfg)
    _eq_push(key)
    total = sum(s["amount"] for s in srcs)
    return {"ok": True, "persisted_to": "etl/equipment.json",
            "saved_note": (f"FY{str(int(fy))[2:]}: " +
                           (", ".join(f"{s['grant']} ${s['amount']:,.0f}" for s in srcs)
                            if srcs else "cleared"))}


def write_equipment_add(body):
    name = (body.get("name") or "").strip()
    if not name:
        return {"error": "a name is required"}
    cfg = _eq_cfg()
    slug = re.sub(r"[^a-z0-9]+", "-", name.lower()).strip("-") or "item"
    taken = {r["key"] for r in rows("SELECT key FROM equipment")}
    key = slug
    n = 2
    while key in taken:
        key = f"{slug}-{n}"
        n += 1
    qty = float(body.get("quantity") or 1) or 1
    each = float(body.get("unit_price") or 0)
    total = float(body.get("price") or 0) or round(qty * each, 2)
    cfg["extra_items"].append({"key": key, "name": name,
                               "vendor": (body.get("vendor") or "").strip() or None,
                               "quantity": qty, "unit_price": each or (total / qty if qty else 0),
                               "price": total,
                               "purchase_year": int(body["purchase_year"]) if body.get("purchase_year") else None,
                               "grant": body.get("grant") or None})
    cfg["removed"] = [k for k in cfg["removed"] if k != key]
    save_json("equipment.json", cfg)
    with db() as cx:
        cx.execute("""INSERT INTO equipment(key,name,vendor,quantity,unit_price,price,
                        purchase_year,grant_code,added_in_app)
                      VALUES(?,?,?,?,?,?,?,?,1)""",
                   (key, name, (body.get("vendor") or "").strip() or None,
                    qty, each or (total / qty if qty else 0), total,
                    int(body["purchase_year"]) if body.get("purchase_year") else None,
                    body.get("grant") or None))
    return {"ok": True, "persisted_to": "etl/equipment.json", "key": key,
            "saved_note": f"{name} added"}


def write_equipment_remove(body):
    key = body.get("key")
    if not key:
        return {"error": "which piece of equipment?"}
    it = one("SELECT name FROM equipment WHERE key=?", (key,))
    cfg = _eq_cfg()
    cfg["extra_items"] = [e for e in cfg["extra_items"] if e.get("key") != key]
    cfg["items"].pop(key, None)
    if key not in cfg["removed"]:
        cfg["removed"].append(key)
    save_json("equipment.json", cfg)
    with db() as cx:
        cx.execute("DELETE FROM equipment_assignments WHERE equipment_id="
                   "(SELECT id FROM equipment WHERE key=?)", (key,))
        cx.execute("DELETE FROM equipment WHERE key=?", (key,))
    return {"ok": True, "persisted_to": "etl/equipment.json",
            "saved_note": f"{(it or {}).get('name', key)} removed - the spreadsheet is untouched"}


def write_grant_budget(body):
    """Set the per-year salary and supply budget for one grant."""
    code = body.get("code")
    if not code:
        return {"error": "a grant code is required"}
    cfg = load_json("grant_budgets.json")
    cfg.setdefault("budgets", {})
    per = cfg["budgets"].setdefault(code, {})
    n = 0
    for fy, vals in (body.get("years") or {}).items():
        sal = float((vals or {}).get("salary") or 0)
        sup = float((vals or {}).get("supplies") or 0)
        trv = float((vals or {}).get("travel") or 0)
        if not sal and not sup and not trv:
            per.pop(str(int(fy)), None)
            continue
        per[str(int(fy))] = {"salary": sal, "supplies": sup, "travel": trv}
        n += 1
    if not per:
        cfg["budgets"].pop(code, None)
    save_json("grant_budgets.json", cfg)
    with db() as cx:
        cx.execute("DELETE FROM grant_budgets WHERE grant_code=?", (code,))
        for fy, v in per.items():
            cx.execute("INSERT INTO grant_budgets"
                       "(grant_code,fiscal_year,salary,supplies,travel) VALUES(?,?,?,?,?)",
                       (code, int(fy), v["salary"], v["supplies"], v.get("travel") or 0))
    total = sum(v["salary"] + v["supplies"] + (v.get("travel") or 0) for v in per.values())
    return {"ok": True, "persisted_to": "etl/grant_budgets.json",
            "saved_note": f"{code}: {n} year(s) budgeted, {total:,.0f} total"}


def write_supply_rates(body):
    """Replace the whole rate table. Written to etl/supply_rates.json."""
    cfg = load_json("supply_rates.json")
    pm, flat = {}, {}
    for row in (body.get("categories") or []):
        name = (row.get("name") or "").strip()
        if not name:
            continue
        v = float(row.get("per_person_month") or 0)
        f = float(row.get("per_year_flat") or 0)
        if v:
            pm[name] = v
        if f:
            flat[name] = f
    restricted = {}
    for row in (body.get("categories") or []):
        name = (row.get("name") or "").strip()
        if name and row.get("restricted_to"):
            restricted[name] = row["restricted_to"]
    cfg["per_person_month"] = pm
    cfg["per_year_flat"] = flat
    cfg["restricted_to"] = restricted
    cfg["lab_wide"] = sorted(
        (row.get("name") or "").strip() for row in (body.get("categories") or [])
        if (row.get("name") or "").strip() and row.get("scope") == "lab")
    cfg["_unmodelled"] = sorted(
        r["name"] for r in (body.get("categories") or [])
        if r.get("name") and not (float(r.get("per_person_month") or 0)
                                  or float(r.get("per_year_flat") or 0)))
    save_json("supply_rates.json", cfg)
    with db() as cx:
        cx.execute("DELETE FROM supply_rates")
        labw = set(cfg["lab_wide"])
        for name in set(pm) | set(flat) | set(restricted) | labw:
            cx.execute("INSERT INTO supply_rates"
                       "(category,per_person_month,per_year_flat,restricted_to,scope)"
                       " VALUES(?,?,?,?,?)",
                       (name, pm.get(name, 0.0), flat.get(name, 0.0), restricted.get(name),
                        "lab" if name in labw else "grant"))
    total = sum(pm.values())
    return {"ok": True, "persisted_to": "etl/supply_rates.json",
            "saved_note": f"{len(pm)} rate(s), ${total:,.2f} per person-month"}


def api_corefac(grant="all"):
    """Core-facility instrument charges: who used what, on which grant, and when.

    Lives on the Analysis tab now that the Orders sheet carries core facilities alongside
    everything else. It takes that tab's GRANT filter so the two agree about whose
    spending is on screen; it is NOT year-filtered, so these are all years.
    """
    WHERE = "t.category='Core Facilities & External Services' AND t.ledger_role='canonical'"
    args = ()
    if grant and grant != "all":
        WHERE += " AND t.grant_id = (SELECT id FROM grants WHERE code = ?)"
        args = (grant,)
    tot = one(f"SELECT COUNT(*) n, COALESCE(SUM(t.total),0) amt FROM transactions t WHERE {WHERE}",
              args)
    return {
        "total": round(tot["amt"], 2), "lines": tot["n"], "grant": grant,
        "rate": one("SELECT per_person_month FROM supply_rates "
                    "WHERE category='Core Facilities & External Services'"),
        "by_instrument": rows(f"""SELECT t.item AS instrument, COUNT(*) uses,
                    ROUND(SUM(t.total),2) amount, ROUND(AVG(t.total),2) avg_charge,
                    MIN(t.date_ordered) first_use, MAX(t.date_ordered) last_use
                 FROM transactions t WHERE {WHERE}
                 GROUP BY t.item ORDER BY amount DESC""", args),
        "by_person": rows(f"""SELECT COALESCE(p.display_name,'(unattributed)') person, p.role,
                    COUNT(*) uses, ROUND(SUM(t.total),2) amount
                 FROM transactions t LEFT JOIN people p ON p.id=t.person_id
                 WHERE {WHERE} GROUP BY p.display_name ORDER BY amount DESC""", args),
        "by_grant": rows(f"""SELECT COALESCE(g.code,'(no project number)') code, g.name,
                    COUNT(*) uses, ROUND(SUM(t.total),2) amount
                 FROM transactions t LEFT JOIN grants g ON g.id=t.grant_id
                 WHERE {WHERE} GROUP BY g.code ORDER BY amount DESC""", args),
        "by_term": rows(f"""SELECT t.cal_year, t.semester, COUNT(*) uses,
                    ROUND(SUM(t.total),2) amount
                 FROM transactions t WHERE {WHERE} AND t.cal_year IS NOT NULL
                 GROUP BY t.cal_year, t.semester
                 ORDER BY t.cal_year, """ + SPAN.sql_order("t.semester"), args),
        "by_instrument_person": rows(f"""SELECT t.item AS instrument,
                    COALESCE(p.display_name,'(unattributed)') person,
                    COUNT(*) uses, ROUND(SUM(t.total),2) amount
                 FROM transactions t LEFT JOIN people p ON p.id=t.person_id
                 WHERE {WHERE} GROUP BY t.item, p.display_name ORDER BY amount DESC""", args),
        "rows": rows(f"""SELECT t.order_no, t.item AS instrument, t.vendor,
                    COALESCE(p.display_name, '—') person, COALESCE(g.code,'—') grant_code,
                    t.date_ordered, t.cal_year, t.semester, t.total, t.source
                 FROM transactions t LEFT JOIN people p ON p.id=t.person_id
                 LEFT JOIN grants g ON g.id=t.grant_id
                 WHERE {WHERE} ORDER BY t.date_ordered DESC NULLS LAST""", args),
    }


def api_routing(category=None, amount=0.0):
    """Which grant should carry the next supply order.

    Policy: spend project grants first and keep the flexible fund in reserve. Within the
    project grants, money that expires soonest goes first - an award you cannot spend
    after next June is worth more today than one running for three more years.
    """
    import datetime as _dt
    today = _dt.date.today()
    cur_fy = current_fiscal_year()
    cfg = load_json("grants.json")
    fallback = primary_fund_code()

    restricted = {r["category"]: r["restricted_to"] for r in rows(
        "SELECT category, restricted_to FROM supply_rates WHERE restricted_to IS NOT NULL")}
    forced = restricted.get(category) if category else None

    is_travel = (category == "Travel")
    out = []
    for row in rows("""SELECT id, code, name, start_date, end_date, travel_allowed FROM grants
                       WHERE """ + spendable_sql()):
        d = grant_by_year(row["id"])
        yr = next((y for y in d["years"] if y["fiscal_year"] == cur_fy), None)
        if is_travel:
            explicit = one("SELECT travel FROM grant_budgets WHERE grant_code=? AND fiscal_year=?",
                           (row["code"], cur_fy))
            budget = (explicit["travel"] if explicit else 0.0)
            spent = (yr["travel_actual"] if yr else 0.0)
        else:
            explicit = one("SELECT supplies FROM grant_budgets WHERE grant_code=? AND fiscal_year=?",
                           (row["code"], cur_fy))
            budget = explicit["supplies"] if explicit else (yr["expected_supplies"] if yr else 0.0)
            spent = (yr["actual"] - (yr["travel_actual"] or 0)) if yr else 0.0
        # can this grant be charged today at all?
        blocked = None
        if row["start_date"] and str(today) < row["start_date"]:
            blocked = f"award has not started (begins {row['start_date']})"
        elif row["end_date"] and str(today) > row["end_date"]:
            blocked = f"award ended {row['end_date']}"
        elif forced and row["code"] != forced:
            blocked = f"{category} is restricted to {forced}"
        elif is_travel and not row["travel_allowed"]:
            blocked = "this award does not permit travel"
        out.append({
            "code": row["code"], "name": row["name"],
            "end_date": row["end_date"], "start_date": row["start_date"],
            "budget_source": "your budget" if explicit else "projection",
            "budget": round(budget, 2), "spent": round(spent, 2),
            "remaining": round(budget - spent, 2),
            "is_fallback": row["code"] == fallback,
            "blocked": blocked,
        })

    def sort_key(g):
        # expiring money first; then whichever has the most headroom
        return (0 if g["end_date"] else 1, g["end_date"] or "9999", -g["remaining"])

    projects = sorted([g for g in out if not g["is_fallback"] and not g["blocked"]
                       and g["remaining"] > 0.005], key=sort_key)
    exhausted = [g for g in out if not g["is_fallback"] and not g["blocked"]
                 and g["remaining"] <= 0.005]
    blocked = [g for g in out if g["blocked"]]
    fb = next((g for g in out if g["is_fallback"]), None)

    order, left = [], float(amount or 0)
    for g in projects:
        if left <= 0 and amount:
            break
        take = min(g["remaining"], left) if amount else g["remaining"]
        order.append({"code": g["code"], "name": g["name"], "amount": round(take, 2),
                      "remaining_after": round(g["remaining"] - take, 2),
                      "reason": (f"expires {g['end_date']}" if g["end_date"] else "no end date set")})
        left -= take
    if amount and left > 0.005 and fb:
        order.append({"code": fb["code"], "name": fb["name"], "amount": round(left, 2),
                      "remaining_after": round(fb["remaining"] - left, 2),
                      "reason": "project budgets exhausted for this fiscal year"})
        left = 0

    return {"fiscal_year": cur_fy, "fy_label": "FY" + str(cur_fy)[2:],
            "today": str(today), "category": category, "amount": round(float(amount or 0), 2),
            "forced_to": forced,
            "projects": projects, "exhausted": exhausted, "blocked": blocked,
            "fallback": fb, "plan": order,
            "unplaced": round(max(0.0, left), 2),
            "project_headroom": round(sum(g["remaining"] for g in projects), 2),
            "categories": [r["name"] for r in rows(
                "SELECT name FROM categories WHERE kind IN ('supplies','services','other','travel','equipment') "
                "ORDER BY name")]}


def api_travel():
    """Every trip and lab event, with app-logged ones marked editable."""
    trips = rows("""SELECT tr.id, tr.app_key, tr.source_row, tr.trip, tr.traveller_raw,
                           COALESCE(p.display_name, tr.traveller_raw, '—') person,
                           tr.location, tr.start_date, tr.end_date, tr.cal_year, tr.semester,
                           tr.airfare, tr.ground, tr.lodging, tr.registration, tr.food, tr.other,
                           tr.total, COALESCE(g.code,'—') grant_code, tr.notes
                    FROM travel tr LEFT JOIN people p ON p.id=tr.person_id
                    LEFT JOIN grants g ON g.id=tr.grant_id
                    ORDER BY tr.start_date DESC NULLS LAST, tr.trip""")
    ov = load_json("travel.json")
    overridden = set((ov.get("overrides") or {}).keys())
    for t in trips:
        # every row is editable: app entries directly, sheet rows via an override
        t["editable"] = True
        t["origin"] = "app" if t["app_key"] else "sheet"
        t["ref"] = t["app_key"] or (str(t["source_row"]) if t["source_row"] else None)
        t["corrected"] = (not t["app_key"]) and str(t["source_row"]) in overridden
        t["date_problem"] = (not t["start_date"]) or (
            t["end_date"] and t["start_date"] and t["end_date"] < t["start_date"])
    return {
        "trips": trips,
        "total": round(sum(t["total"] or 0 for t in trips), 2),
        "app_logged": sum(1 for t in trips if t["editable"]),
        "by_person": rows("""SELECT COALESCE(p.display_name, tr.traveller_raw, '—') person,
                    COUNT(*) trips, ROUND(SUM(tr.total),2) amount
                 FROM travel tr LEFT JOIN people p ON p.id=tr.person_id
                 GROUP BY person ORDER BY amount DESC"""),
        "by_grant": rows("""SELECT COALESCE(g.code,'(none)') code, COUNT(*) trips,
                    ROUND(SUM(tr.total),2) amount
                 FROM travel tr LEFT JOIN grants g ON g.id=tr.grant_id
                 GROUP BY code ORDER BY amount DESC"""),
        "by_year": rows("""SELECT cal_year, COUNT(*) trips, ROUND(SUM(total),2) amount
                 FROM travel WHERE cal_year IS NOT NULL GROUP BY cal_year ORDER BY cal_year"""),
        "by_kind": rows("""SELECT ROUND(SUM(airfare),2) airfare, ROUND(SUM(ground),2) ground,
                    ROUND(SUM(lodging),2) lodging, ROUND(SUM(registration),2) registration,
                    ROUND(SUM(food),2) food, ROUND(SUM(other),2) other FROM travel"""),
        "people": [r["display_name"] for r in rows(
            "SELECT display_name FROM people WHERE status<>'departed' ORDER BY display_name")],
        "grants": rows("SELECT code, name FROM grants WHERE " + spendable_sql() + " ORDER BY name"),
    }


def write_travel(body):
    """Add or update a trip. A sheet row is corrected via an override keyed by its row
    number; the spreadsheet is never written to."""
    cfg = load_json("travel.json")
    cfg.setdefault("entries", [])
    cfg.setdefault("overrides", {})
    parts_only = ("airfare", "ground", "lodging", "registration", "food", "other")

    if (body.get("origin") == "sheet") and body.get("ref"):
        row = str(int(body["ref"]))
        o = {k: (body.get(k) or None) for k in
             ("trip", "traveller", "location", "start_date", "end_date", "grant_code", "notes")}
        for k in parts_only:
            o[k] = float(body.get(k) or 0)
        cfg["overrides"][row] = o
        save_json("travel.json", cfg)
        do_reimport()
        return {"ok": True, "persisted_to": "etl/travel.json",
                "saved_note": f"sheet row {row} corrected · {money_str(sum(o[k] for k in parts_only))}"}

    key = (body.get("key") or body.get("ref") or "").strip()
    if not key:
        import datetime as _d
        base = _d.datetime.now().strftime("t%Y%m%d%H%M%S")
        existing = {e.get("key") for e in cfg["entries"]}
        key = base
        n = 1
        while key in existing:
            n += 1
            key = f"{base}-{n}"
    parts = {k: float(body.get(k) or 0) for k in
             ("airfare", "ground", "lodging", "registration", "food", "other")}
    entry = {"key": key,
             "trip": (body.get("trip") or "").strip() or "(untitled)",
             "traveller": (body.get("traveller") or "").strip() or None,
             "location": (body.get("location") or "").strip() or None,
             "start_date": body.get("start_date") or None,
             "end_date": body.get("end_date") or None,
             "grant_code": body.get("grant_code") or None,
             "notes": (body.get("notes") or "").strip() or None}
    entry.update(parts)
    entry["total"] = round(sum(parts.values()), 2)
    cfg["entries"] = [e for e in cfg["entries"] if e.get("key") != key] + [entry]
    save_json("travel.json", cfg)
    do_reimport()
    return {"ok": True, "persisted_to": "etl/travel.json", "key": key,
            "saved_note": f"{entry['trip']} · {money_str(entry['total'])}"}


def money_str(v):
    return f"${v:,.2f}"


def remove_travel(body):
    if not body.get("confirm"):
        return {"error": "removal must be confirmed"}
    ref = str(body.get("key") or body.get("ref") or "")
    cfg = load_json("travel.json")
    if body.get("origin") == "sheet":
        sup = cfg.setdefault("suppress_rows", [])
        if ref not in [str(x) for x in sup]:
            sup.append(ref)
        cfg.get("overrides", {}).pop(ref, None)
        save_json("travel.json", cfg)
        do_reimport()
        return {"ok": True, "persisted_to": "etl/travel.json",
                "saved_note": f"sheet row {ref} hidden - your spreadsheet is unchanged"}
    before = len(cfg.get("entries") or [])
    cfg["entries"] = [e for e in (cfg.get("entries") or []) if e.get("key") != ref]
    if len(cfg["entries"]) == before:
        return {"error": f"{ref!r} is not a trip logged in the app"}
    save_json("travel.json", cfg)
    do_reimport()
    return {"ok": True, "persisted_to": "etl/travel.json", "saved_note": "trip removed"}


def api_issues():
    cfg = load_json("issues.json")
    done = set(cfg.get("dismissed") or [])
    all_rows = rows("SELECT severity, area, locator, detail, key FROM issues "
                    "ORDER BY CASE severity WHEN 'error' THEN 0 WHEN 'warning' THEN 1 "
                    "ELSE 2 END, id DESC")
    return {"rows":      [r for r in all_rows if r["key"] not in done],
            "reviewed":  [r for r in all_rows if r["key"] in done]}


def write_issue_dismiss(body):
    """Mark order problems as reviewed (or put them back). Reviewed keys stay hidden
    across re-imports, so the tab only ever shows something new."""
    cfg = load_json("issues.json")
    done = list(cfg.get("dismissed") or [])
    if body.get("all"):
        add = [r["key"] for r in rows("SELECT key FROM issues WHERE key IS NOT NULL")]
    else:
        add = [k for k in (body.get("keys") or []) if k]
    for k in add:
        if k not in done:
            done.append(k)
    for k in (body.get("restore") or []):
        done = [x for x in done if x != k]
    if body.get("restore_all"):
        done = []
    cfg["dismissed"] = done
    save_json("issues.json", cfg)
    return {"ok": True, "reviewed": len(done)}


# ------------------------------------------------------------------ audit
ADMIN_DIR = os.path.join(ROOT, "data", "raw", "admin")


def api_audit(fund=None):
    """Compare the administration's expense statements against the lab's own record.

    Nothing here feeds a balance or a projection - see analysis/audit.py. The two
    ledgers are held apart on purpose so a disagreement stays visible.
    """
    import audit as audit_mod
    try:
        au = audit_mod.Audit(DB, cfg=load_json("audit.json"))
        funds = au.funds()
    except sqlite3.OperationalError:
        # a database built before the audit tables existed
        return {"available": False, "funds": [], "report": None,
                "hint": "re-import the sheets to build the audit tables"}
    if not funds:
        return {"available": True, "funds": [], "report": None,
                "hint": f"drop the expense-detail .xlsx from your admin staff into "
                        f"data/raw/admin/ (or use the button above) and re-import"}
    code = fund if fund and any(f["code"] == fund for f in funds) else funds[0]["code"]
    rep = au.report(code)
    rep["available"] = True
    rep["funds"] = funds
    # Funds with no statement yet. Only dollar funds: a source awarded in person-months is
    # not an account the university bills against, so there is no expense detail to ask for
    # and listing it here would send you chasing a document that cannot exist.
    rep["untracked"] = [dict(r) for r in rows(
        "SELECT code, name, status FROM grants WHERE code NOT IN "
        "(SELECT DISTINCT project_number FROM admin_charges) "
        "AND status='active' AND unit='dollars' ORDER BY name")]
    return rep


def _audit_cfg():
    cfg = load_json("audit.json")
    cfg.setdefault("decisions", {})
    cfg.setdefault("links", {})
    cfg.setdefault("ignore_files", [])
    return cfg


def write_audit_decide(body):
    """Your ruling on one charge: 'explained' (you know what it is, stop showing it as
    a question), 'flagged' (chase this with the admin staff), or cleared."""
    key = (body or {}).get("key")
    if not key:
        return {"error": "no charge given"}
    cfg = _audit_cfg()
    state = (body.get("state") or "").strip()
    if state in ("", "open", "clear"):
        cfg["decisions"].pop(key, None)
    else:
        if state not in ("explained", "flagged"):
            return {"error": f"unknown state {state!r}"}
        cfg["decisions"][key] = {"state": state,
                                 "note": (body.get("note") or "").strip()[:400],
                                 "at": _now_stamp()}
    save_json("audit.json", cfg)
    return {"ok": True, "decisions": len(cfg["decisions"])}


def write_audit_link(body):
    """Pair university charges with an order in the lab's log by hand, for the ones the
    matcher would not commit to. Several charges may be pinned to one order, which is how
    a bundle is recorded - one line in the register, an instrument and its accessories on
    the statement. Passing no ref breaks the pairing."""
    body = body or {}
    key = body.get("key")
    if not key and not body.get("keys"):
        return {"error": "no charge given"}
    cfg = _audit_cfg()
    ref = (body.get("ref") or "").strip()
    keys = [k for k in (body.get("keys") or [key]) if k]
    if ref:
        for k in keys:
            cfg["links"][k] = ref
    else:
        for k in keys:
            cfg["links"].pop(k, None)
    save_json("audit.json", cfg)
    return {"ok": True, "links": len(cfg["links"]), "paired": len(keys)}


def write_audit_balance(body):
    """Record the fund balance report. This is the control total the expense detail is
    checked against - the one figure that can show money being charged without being
    itemised - so it is entered rather than derived."""
    body = body or {}
    code = (body.get("fund") or "").strip()
    if not code:
        return {"error": "no fund given"}
    cfg = _audit_cfg()
    cfg.setdefault("balances", {})
    if body.get("clear"):
        cfg["balances"].pop(code, None)
        save_json("audit.json", cfg)
        return {"ok": True, "cleared": code}
    num = lambda k: None if body.get(k) in (None, "") else round(float(
        str(body[k]).replace("$", "").replace(",", "").strip()), 2)
    try:
        rec = {"as_of": (body.get("as_of") or "").strip() or _now_stamp()[:10],
               "budget": num("budget") or 0.0,
               "actuals": num("actuals") or 0.0,
               "non_labor_commitments": num("non_labor_commitments") or 0.0,
               "labor_commitments": num("labor_commitments") or 0.0,
               "available": num("available"),
               "pending_budget": num("pending_budget") or 0.0,
               "note": (body.get("note") or "").strip()[:300]}
    except ValueError as e:
        return {"error": f"could not read a figure: {e}"}
    derived = round(rec["budget"] - rec["actuals"] - rec["non_labor_commitments"]
                    - rec["labor_commitments"], 2)
    if rec["available"] is None:
        rec["available"] = derived
    cfg["balances"][code] = rec
    save_json("audit.json", cfg)
    return {"ok": True, "fund": code, "available_derived": derived,
            "adds_up": abs(rec["available"] - derived) < 0.02}


def write_audit_upload(body):
    """Accept a statement from the browser, save it beside the other snapshots, and
    rebuild. The file is written into data/raw/admin/, which git tracks, so it is part
    of the record rather than something living only in a Downloads folder."""
    import base64, binascii
    name = os.path.basename((body or {}).get("name") or "").strip()
    if not name.lower().endswith((".xlsx", ".xlsm")):
        return {"error": "that is not an .xlsx file - export the statement from Excel "
                         "or Google Sheets first"}
    name = re.sub(r"[^A-Za-z0-9._ ()-]", "_", name)
    try:
        raw = base64.b64decode((body.get("data") or "").split(",")[-1], validate=True)
    except (binascii.Error, ValueError) as e:
        return {"error": f"could not read the upload: {e}"}
    if not raw.startswith(b"PK"):
        return {"error": "that file is not a real .xlsx workbook"}
    os.makedirs(ADMIN_DIR, exist_ok=True)
    dest = os.path.join(ADMIN_DIR, name)
    replaced = os.path.exists(dest)
    with open(dest + ".tmp", "wb") as f:
        f.write(raw)
    os.replace(dest + ".tmp", dest)
    cfg = _audit_cfg()
    if name in cfg["ignore_files"]:
        cfg["ignore_files"] = [f for f in cfg["ignore_files"] if f != name]
        save_json("audit.json", cfg)
    dlog("AUDIT-UPLOAD", f"{name} ({len(raw):,} bytes){' - replaced' if replaced else ''}")
    out = do_reimport()
    return {"ok": out.get("ok", False), "filename": name, "replaced": replaced,
            "bytes": len(raw), "import": out}


def write_audit_forget(body):
    """Stop reading a statement. The file itself is left where it is - it is in git, and
    deleting the evidence is not this app's job - so this is undone by clearing the entry."""
    name = os.path.basename((body or {}).get("filename") or "").strip()
    if not name:
        return {"error": "no statement given"}
    cfg = _audit_cfg()
    if body.get("restore"):
        cfg["ignore_files"] = [f for f in cfg["ignore_files"] if f != name]
    elif name not in cfg["ignore_files"]:
        cfg["ignore_files"].append(name)
    save_json("audit.json", cfg)
    return {"ok": True, "import": do_reimport()}


def _now_stamp():
    import datetime as _dt
    return _dt.datetime.now().strftime("%Y-%m-%d %H:%M")


# ------------------------------------------------------------------ writes
# Every settings file that files something under a grant's project number. Renaming one
# has to move all of them together, which is exactly why it is done here and not by hand.
CODE_KEYED_FILES = ["grants.json", "effort_overrides.json", "grant_budgets.json",
                    "equipment.json", "travel.json", "audit.json", "supply_rates.json",
                    "funding_sources.json"]


def _retag(node, old, new):
    """Rewrite a project number wherever it is used as an identifier. Returns (node, n).

    Deliberately exact-match only: a dict KEY that is the code, a key that begins
    `<code>|` (how the audit ledger files a charge), or a string VALUE that is exactly the
    code. Prose is never touched - a note that happens to mention the grant by name keeps
    saying what it said, and only things that actually point at the grant move.
    """
    n = 0
    if isinstance(node, dict):
        out = {}
        for k, v in node.items():
            nk = k
            if isinstance(k, str):
                if k == old:
                    nk, n = new, n + 1
                elif k.startswith(old + "|"):
                    nk, n = new + k[len(old):], n + 1
            nv, c = _retag(v, old, new)
            n += c
            out[nk] = nv
        return out, n
    if isinstance(node, list):
        out = []
        for v in node:
            if isinstance(v, str) and v == old:
                out.append(new)
                n += 1
            else:
                nv, c = _retag(v, old, new)
                n += c
                out.append(nv)
        return out, n
    if isinstance(node, str) and node == old:
        return new, 1
    return node, 0


def rename_grant_code(old, new):
    """Give a funding source a different project number, and move everything with it.

    The code is the identifier the whole app files things under - budgets, assignments,
    audit rulings, supply restrictions - so changing it in one place and not the rest
    would orphan the others silently. Everything moves together or nothing does.
    """
    old, new = (old or "").strip(), (new or "").strip()
    if not new:
        return {"error": "a project number is required"}
    if new == old:
        return {"ok": True, "changed": False, "saved_note": "the project number is unchanged"}
    if len(new) > 64 or any(ch in new for ch in "|\n\t"):
        return {"error": "a project number cannot contain '|', a tab or a newline"}
    if not one("SELECT 1 FROM grants WHERE code=?", (old,)):
        return {"error": f"no funding source with the project number {old!r}"}
    if one("SELECT 1 FROM grants WHERE code=?", (new,)):
        return {"error": f"{new!r} is already used by another funding source"}

    touched, total = {}, 0
    for fn in CODE_KEYED_FILES:
        cfg = load_json(fn)
        if not cfg:
            continue
        moved, n = _retag(cfg, old, new)
        if n:
            save_json(fn, moved)
            touched[fn] = n
            total += n

    # The code on a sheet-derived grant comes off its tab, so the sheet would undo this on
    # the next import. This is what makes it stick - see canon_code in etl/extract.py.
    g = load_json("grants.json")
    ov = {k: v for k, v in (g.get("code_overrides") or {}).items() if not k.startswith("_")}
    # collapse a chain: renaming A->B then B->C should read A->C, not two hops
    ov = {k: (new if v == old else v) for k, v in ov.items()}
    if old not in ov.values():
        ov[old] = new
    g["code_overrides"] = ov
    g.setdefault("_code_overrides_note",
                 "Project numbers changed in the app. A grant read from a spreadsheet tab "
                 "takes its code from that tab, so this is what stops the sheet putting the "
                 "old number back on the next import. Applied to tabs, the Main registry "
                 "and the Project Number on order lines alike.")
    save_json("grants.json", g)

    with db() as cx:
        cx.execute("UPDATE grants SET code=? WHERE code=?", (new, old))
        cx.execute("UPDATE effort SET grant_code_raw=? WHERE grant_code_raw=?", (new, old))
        cx.execute("UPDATE equipment SET grant_code=? WHERE grant_code=?", (new, old))
        cx.execute("UPDATE equipment_assignments SET grant_code=? WHERE grant_code=?", (new, old))
        cx.execute("UPDATE grant_budgets SET grant_code=? WHERE grant_code=?", (new, old))
        cx.execute("UPDATE supply_rates SET restricted_to=? WHERE restricted_to=?", (new, old))

    where = ", ".join(f"{k.replace('.json','')} ({v})" for k, v in sorted(touched.items()))
    return {"ok": True, "changed": True, "old": old, "new": new,
            "touched": touched, "references": total,
            "saved_note": (f"{old} → {new} · {total} reference(s) moved"
                           + (f" in {where}" if where else " (nothing else referenced it)"))}


def write_grant(body):
    code = body["code"]
    # A new project number is a rename of the identifier everything else is filed under,
    # so it runs first and the rest of this edit applies to the new code.
    renamed = None
    if (body.get("new_code") or "").strip() and body["new_code"].strip() != code:
        renamed = rename_grant_code(code, body["new_code"])
        if renamed.get("error"):
            return renamed
        code = renamed["new"]

    cfg = load_json("grants.json")
    cfg.setdefault("status_overrides", {})
    cfg.setdefault("active_periods", {})
    # Only claim a status override when something it actually governs was edited.
    # Creating one for an unrelated change (a fringe switch, a travel flag) leaves an
    # entry carrying nothing but a note, which on rebuild reads as "set status to null".
    if any(body.get(k) for k in ("status", "name")) or code in cfg["status_overrides"]:
        e = cfg["status_overrides"].setdefault(code, {})
        for k in ("status", "name"):
            if body.get(k):
                e[k] = body[k]
        e["note"] = body.get("note", e.get("note", "edited in app"))
    if "travel_allowed" in body:
        tna = cfg.setdefault("travel_not_allowed", [])
        if body["travel_allowed"]:
            cfg["travel_not_allowed"] = [c for c in tna if c != code]
        elif code not in tna:
            tna.append(code)
    if "start_date" in body or "end_date" in body:
        per = cfg["active_periods"].setdefault(code, {})
        if "start_date" in body:
            per["start"] = body["start_date"] or None
        if "end_date" in body:
            per["end"] = body["end_date"] or None
        if not per.get("start") and not per.get("end"):
            cfg["active_periods"].pop(code, None)
    # What a source is measured in, and whether a month charged to it carries fringe.
    # Kept in its own block so it applies to any source, however it first got here -
    # read off a sheet, seeded from funding_sources.json, or created in the app.
    unit_keys = ("unit", "covers_fringe", "total_person_months")
    if any(k in body for k in unit_keys):
        ss = cfg.setdefault("source_settings", {})
        e2 = ss.setdefault(code, {})
        if "unit" in body:
            e2["unit"] = "person_months" if body["unit"] == "person_months" else "dollars"
        if "covers_fringe" in body:
            e2["covers_fringe"] = bool(body["covers_fringe"])
        if "total_person_months" in body:
            v = body["total_person_months"]
            e2["total_person_months"] = None if v in (None, "") else float(v)
    save_json("grants.json", cfg)
    with db() as cx:
        cx.execute("UPDATE grants SET status=COALESCE(?,status), name=COALESCE(?,name) WHERE code=?",
                   (body.get("status"), body.get("name"), code))
        if "travel_allowed" in body:
            cx.execute("UPDATE grants SET travel_allowed=? WHERE code=?",
                       (1 if body["travel_allowed"] else 0, code))
        if "start_date" in body or "end_date" in body:
            per = (cfg.get("active_periods") or {}).get(code, {})
            cx.execute("UPDATE grants SET start_date=?, end_date=? WHERE code=?",
                       (per.get("start"), per.get("end"), code))
        e2 = (cfg.get("source_settings") or {}).get(code, {})
        if "unit" in e2:
            cx.execute("UPDATE grants SET unit=? WHERE code=?", (e2["unit"], code))
        if "covers_fringe" in e2:
            cx.execute("UPDATE grants SET covers_fringe=? WHERE code=?",
                       (1 if e2["covers_fringe"] else 0, code))
        if "total_person_months" in e2:
            cx.execute("UPDATE grants SET total_person_months=? WHERE code=?",
                       (e2["total_person_months"], code))
    if renamed:
        # A code change reaches the spreadsheet parse, so the database has to be rebuilt
        # from it rather than patched - the same rule every other structural edit follows.
        do_reimport()
    stored = one("SELECT name, status, start_date, end_date, unit, covers_fringe, "
                 "total_person_months FROM grants WHERE code=?", (code,))
    note = None
    if stored:
        note = (f"{stored['name']} · {stored['status']} · "
                f"{stored['start_date'] or 'open'} → {stored['end_date'] or 'open'}")
        if stored["unit"] == "person_months":
            cap = stored["total_person_months"]
            note += (f" · {cap:g} person-months" if cap else " · uncapped person-months")
            note += (", with fringe" if stored["covers_fringe"] else ", base salary only")
    out = {"ok": True, "persisted_to": "etl/grants.json", "stored": stored, "saved_note": note,
           "code": code}
    if renamed and renamed.get("changed"):
        out["renamed"] = renamed
        out["saved_note"] = renamed["saved_note"] + (f" · {note}" if note else "")
    return out


def grant_impact(q):
    """What removing a grant would affect. Read-only."""
    code = q.get("code", [""])[0]
    g = one("SELECT id, code, name, status, source_sheet, starting_balance FROM grants WHERE code=?",
            (code,))
    if not g:
        return {"error": f"unknown grant {code!r}"}
    gid = g["id"]
    tx = one("""SELECT COUNT(*) n, COALESCE(SUM(CASE WHEN ledger_role='canonical' THEN total END),0) amt
                FROM transactions WHERE grant_id=?""", (gid,))
    cfg = load_json("grants.json")
    from_app = any(x.get("code") == code for x in (cfg.get("extra_grants") or []))
    return {"grant": dict(g), "from_app": from_app,
            "orders": tx["n"], "order_dollars": tx["amt"],
            "travel": one("SELECT COUNT(*) n FROM travel WHERE grant_id=?", (gid,))["n"],
            "assignments": one("SELECT COUNT(*) n FROM effort WHERE grant_id=?", (gid,))["n"],
            "budget_years": one("SELECT COUNT(*) n FROM grant_budgets WHERE grant_code=?", (code,))["n"],
            "restricted_categories": [r["category"] for r in rows(
                "SELECT category FROM supply_rates WHERE restricted_to=?", (code,))],
            "is_primary": primary_fund_code() == code}


def add_grant(body):
    code = (body.get("code") or "").strip()
    if not code:
        return {"error": "a project number is required"}
    if one("SELECT 1 FROM grants WHERE code=?", (code,)):
        return {"error": f"{code!r} already exists"}
    cfg = load_json("grants.json")
    cfg.setdefault("extra_grants", [])
    if any(x.get("code") == code for x in cfg["extra_grants"]):
        return {"error": f"{code!r} is already defined in the app"}
    # A source is awarded either in money or in time, and that choice decides which
    # capacity field means anything. Storing both would invite them to disagree.
    unit = "person_months" if body.get("unit") == "person_months" else "dollars"
    months = body.get("total_person_months")
    entry = {"code": code,
             "name": (body.get("name") or code).strip(),
             "status": body.get("status") or "active",
             "unit": unit,
             "starting_balance": (float(body.get("starting_balance") or 0) or None
                                  if unit == "dollars" else None),
             "total_person_months": (float(months) if unit == "person_months"
                                     and months not in (None, "") else None),
             "covers_fringe": bool(body.get("covers_fringe", True)),
             "kind": body.get("kind") or None,
             "start_date": body.get("start_date") or None,
             "end_date": body.get("end_date") or None,
             "notes": body.get("notes") or None}
    cfg["extra_grants"].append(entry)
    # a code that was previously removed should stop being suppressed
    cfg["ignore_grants"] = [c for c in (cfg.get("ignore_grants") or []) if c != code]
    save_json("grants.json", cfg)
    r = do_reimport()
    made = one("SELECT code, name, status FROM grants WHERE code=?", (code,))
    return r | {"ok": bool(made), "added": code,
                "error": None if made else f"{code} did not appear after the rebuild",
                "persisted_to": "etl/grants.json",
                "saved_note": (f"{entry['name']} ({code}) added" if made else "")}


def remove_grant(body):
    code = body.get("code")
    if not body.get("confirm"):
        return {"error": "removal must be confirmed"}
    g = one("SELECT id, name, source_sheet FROM grants WHERE code=?", (code,))
    if not g:
        return {"error": f"unknown grant {code!r}"}
    cfg = load_json("grants.json")
    if primary_fund_code() == code:
        return {"error": f"{code} is the fund the runway tracks - point primary_fund at another "
                         f"grant in etl/grants.json before removing it"}
    before = len(cfg.get("extra_grants") or [])
    cfg["extra_grants"] = [x for x in (cfg.get("extra_grants") or []) if x.get("code") != code]
    from_app = len(cfg["extra_grants"]) != before
    if not from_app:
        # it comes from the spreadsheet, so suppress it there
        ig = cfg.setdefault("ignore_grants", [])
        if code not in ig:
            ig.append(code)
            ig.sort()
    cfg.get("status_overrides", {}).pop(code, None)
    cfg.get("active_periods", {}).pop(code, None)
    save_json("grants.json", cfg)
    # its own per-year budget goes too
    gb = load_json("grant_budgets.json")
    if (gb.get("budgets") or {}).pop(code, None) is not None:
        save_json("grant_budgets.json", gb)
    r = do_reimport()
    gone = not one("SELECT 1 FROM grants WHERE code=?", (code,))
    note = (f"{g['name']} ({code}) removed"
            + ("" if from_app else " - suppressed from the spreadsheet import")) if gone \
        else f"{code} came back on re-import"
    return r | {"ok": gone, "error": None if gone else note,
                "persisted_to": "etl/grants.json", "saved_note": note}


def write_person(body):
    cfg = load_json("people.json")
    target = body["display_name"]
    found = None
    for p in cfg.get("people", []):
        if p["display_name"] == target:
            found = p
            break
    if not found:
        found = {"display_name": target, "aliases": [target], "confident": True}
        cfg.setdefault("people", []).append(found)
    for k in ("role", "netid", "notes", "salary_block_row"):
        if body.get(k) not in (None, ""):
            found[k] = body[k]
    for k in ("start_date", "end_date"):
        if k in body:
            found[k] = body[k] or None
    if body.get("new_name"):
        found["display_name"] = body["new_name"]
        if target not in found.get("aliases", []):
            found.setdefault("aliases", []).append(target)
    # editing a person is itself a review, so the identity stops being a guess
    found["confident"] = True
    nt = (found.get("notes") or "")
    if "CONFIRM" in nt.upper() or "guessed" in nt.lower():
        found.pop("notes", None)
    save_json("people.json", cfg)
    with db() as cx:
        cx.execute("UPDATE people SET display_name=COALESCE(?,display_name), role=COALESCE(?,role),"
                   " status=CASE WHEN status='unconfirmed' THEN 'active' ELSE status END,"
                   " start_date=?, end_date=? WHERE display_name=?",
                   (body.get("new_name"), body.get("role"),
                    found.get("start_date"), found.get("end_date"), target))
    if body.get("_diag"):
        dlog("PERSON-DIAG", f"{target}: {json.dumps(body['_diag'])}")
    if not (body.get("start_date") or "").strip() and not (body.get("end_date") or "").strip():
        dlog("PERSON-NODATES", f"{target}: both date fields arrived empty")
    stored = one("SELECT display_name, start_date, end_date FROM people WHERE display_name=?",
                 (body.get("new_name") or target,))
    note = None
    if stored:
        note = (f"{stored['display_name']}: "
                f"{stored['start_date'] or 'no start'} → {stored['end_date'] or 'indefinite'}")
    return {"ok": True, "persisted_to": "etl/people.json", "stored": stored, "saved_note": note}


def write_effort_save_all(body=None):
    """Write every cell of the grid back to etl/effort_overrides.json.

    Each cell already saves the moment you edit it, so this normally finds nothing to
    do. It exists so you can be certain, and because it is the one thing that catches
    drift: if the database and the settings file ever disagree, the file is what
    survives a rebuild, and this makes the file match what you are looking at.
    """
    cfg = load_json("effort_overrides.json")
    before = cfg.get("assignments") or []

    flags = {(r["person_id"], r["cal_year"], r["semester"]): bool(r["ignore_warning"])
             for r in rows("SELECT person_id, cal_year, semester, ignore_warning FROM cell_flags")}

    # Rows generated by a funding run are deliberately NOT written back as cell
    # assignments. They already have a home - the `spans` list - and freezing them here
    # would detach every run in the grid at once, which is the exact opposite of what a
    # button called "Save grid" should do.
    cells = {}
    for r in rows("""SELECT e.person_id, p.display_name, e.cal_year, e.semester,
                            COALESCE(g.code, e.grant_code_raw) AS code, e.category, e.covers,
                            e.pm_salary, e.pm_supplies, e.salary_fringe, e.fund_slot,
                            e.start_date, e.end_date
                     FROM effort e
                     JOIN people p ON p.id = e.person_id
                     LEFT JOIN grants g ON g.id = e.grant_id
                     WHERE e.span_id IS NULL
                     ORDER BY p.display_name, e.cal_year, e.semester, e.fund_slot"""):
        k = (r["display_name"], r["cal_year"], r["semester"])
        src = {"grant_code": r["code"],
               "category": r["category"] or "Salaries & Fringe",
               "covers": r["covers"] or "salary",
               "pm_salary": round(r["pm_salary"] or 0, 4),
               "pm_supplies": round(r["pm_supplies"] or 0, 4),
               "salary_fringe": round(r["salary_fringe"] or 0, 2)}
        if r["start_date"]:
            src["start_date"] = r["start_date"]
        if r["end_date"]:
            src["end_date"] = r["end_date"]
        cells.setdefault(k, {"pid": r["person_id"], "sources": []})["sources"].append(src)

    out = []
    for (person, year, sem), v in sorted(cells.items(), key=lambda kv: (kv[0][0], kv[0][1], kv[0][2])):
        entry = {"person": person, "cal_year": year, "semester": sem, "sources": v["sources"]}
        if flags.get((v["pid"], year, sem)):
            entry["ignore_warning"] = True
        out.append(entry)

    # Anything in the file that this grid cannot account for is KEPT, never pruned. Two
    # kinds land here: a cell you deliberately emptied, and an entry naming a person who
    # no longer exists under that name - stale, inert, but not ours to delete behind your
    # back. They are reported instead.
    known = {r["display_name"] for r in rows("SELECT display_name FROM people")}
    live = {(e["person"], e["cal_year"], e["semester"]) for e in out}
    stale = []
    for a in before:
        k = (a.get("person"), int(a.get("cal_year") or 0), a.get("semester"))
        if k in live:
            continue
        out.append(a)
        if a.get("sources") and a.get("person") not in known:
            stale.append(a)

    def canon(lst):
        return sorted(json.dumps(x, sort_keys=True) for x in lst)

    changed = canon(before) != canon(out)
    cfg["assignments"] = out
    save_json("effort_overrides.json", cfg)
    n = sum(len(e.get("sources") or []) for e in out)
    who = sorted({a["person"] for a in stale})
    note = (f"{len(out)} cells, {n} assignments written" if changed
            else f"already saved - {len(out)} cells, {n} assignments")
    if stale:
        note += (f" · {len(stale)} stale entr{'y' if len(stale) == 1 else 'ies'} kept for "
                 + ", ".join(f"{w!r}" for w in who[:3]) + " (no such person any more)")
    return {"ok": True, "persisted_to": "etl/effort_overrides.json",
            "cells": len(out), "sources": n, "changed": changed,
            "stale": [{"person": a["person"], "cal_year": a["cal_year"],
                       "semester": a["semester"]} for a in stale],
            "saved_note": note}


def write_effort(body):
    """Write the full source list for one (person, semester) cell."""
    cfg = load_json("effort_overrides.json")
    cfg.setdefault("assignments", [])
    person, year, sem = body["person"], int(body["cal_year"]), body["semester"]

    def norm(sc):
        cov = sc.get("covers") or "salary"
        pm_sal = float(sc.get("pm_salary") or 0)
        pm_sup = float(sc.get("pm_supplies") or 0)
        dol = float(sc.get("salary_fringe") or 0)
        # Dates within the term are the precise form of the same statement, so when they
        # are given the months come from them and are not merely checked against them.
        sd = (sc.get("start_date") or "").strip() or None
        ed = (sc.get("end_date") or "").strip() or None
        if sd or ed:
            mo = SPAN.months_for(year, sem, sd, ed)
            pm_sal = mo if cov != "supplies" else 0.0
            pm_sup = mo if cov != "salary" else 0.0
        if cov == "supplies":            # supplies-only funds never carry salary
            pm_sal, dol = 0.0, 0.0
        out = {"grant_code": (sc.get("grant_code") or None),
               "category": sc.get("category") or "Salaries & Fringe",
               "covers": cov,
               "pm_salary": pm_sal,
               "pm_supplies": pm_sup,
               "salary_fringe": dol}
        if sd:
            out["start_date"] = sd
        if ed:
            out["end_date"] = ed
        return out

    srcs = [norm(x) for x in (body.get("sources") or [])]
    srcs = [x for x in srcs
            if x["grant_code"] or x["pm_salary"] or x["salary_fringe"] or x["pm_supplies"]]

    # one entry per cell; drop any older entry for the same cell, including the legacy shape
    def same_cell(a):
        return (a.get("person") == person and int(a.get("cal_year", 0)) == year
                and a.get("semester") == sem)
    prev = next((a for a in cfg["assignments"] if same_cell(a)), None)
    ignore = bool(body["ignore_warning"]) if "ignore_warning" in body \
        else bool(prev and prev.get("ignore_warning"))
    cfg["assignments"] = [a for a in cfg["assignments"] if not same_cell(a)]
    entry = {"person": person, "cal_year": year, "semester": sem, "sources": srcs}
    if ignore:
        entry["ignore_warning"] = True
    cfg["assignments"].append(entry)

    # Editing one semester of a longer run takes that semester OUT of the run: the rest of
    # the run carries on, and re-saving the run later will not reclaim this cell. Recording
    # it against the run itself is what makes that survive a rebuild.
    detached_from = []
    for sid in {r["span_id"] for r in rows(
            """SELECT DISTINCT e.span_id FROM effort e JOIN people p ON p.id = e.person_id
               WHERE p.display_name=? AND e.cal_year=? AND e.semester=? AND e.span_id IS NOT NULL""",
            (person, year, sem))}:
        for sp in (cfg.get("spans") or []):
            if sp.get("id") != sid:
                continue
            marks = set(sp.get("detached") or [])
            marks.add(f"{year}-{sem}")
            sp["detached"] = sorted(marks)
            detached_from.append(sid)
    save_json("effort_overrides.json", cfg)

    with db() as cx:
        pid = cx.execute("SELECT id FROM people WHERE display_name=?", (person,)).fetchone()
        if not pid:
            return {"error": f"unknown person {person!r}"}
        pid = pid[0]
        cx.execute("DELETE FROM effort WHERE person_id=? AND cal_year=? AND semester=?", (pid, year, sem))
        cx.execute("INSERT OR REPLACE INTO cell_flags(person_id,cal_year,semester,ignore_warning)"
                   " VALUES(?,?,?,?)", (pid, year, sem, 1 if ignore else 0))
        for slot, sc in enumerate(srcs, 1):
            gid = cx.execute("SELECT id FROM grants WHERE code=?", (sc["grant_code"],)).fetchone()
            cx.execute("""INSERT INTO effort(person_id,cal_year,semester,grant_id,grant_code_raw,
                          pm_supplies,pm_salary,salary_fringe,fund_slot,category,covers,
                          start_date,end_date,span_id)
                          VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,NULL)""",
                       (pid, year, sem, gid[0] if gid else None, sc["grant_code"],
                        sc["pm_supplies"], sc["pm_salary"], sc["salary_fringe"], slot,
                        sc["category"], sc["covers"],
                        sc.get("start_date"), sc.get("end_date")))
    out = {"ok": True, "persisted_to": "etl/effort_overrides.json", "sources": len(srcs),
           "ignore_warning": ignore}
    if detached_from:
        out["detached_from"] = detached_from
        out["saved_note"] = (f"{sem} {year} now stands on its own · "
                             f"the rest of the run{'s' if len(detached_from) > 1 else ''} "
                             f"{'they' if len(detached_from) > 1 else 'it'} came from "
                             f"{'are' if len(detached_from) > 1 else 'is'} unchanged")
    return out


def _monthly_cost(pid, fiscal_year, covers_fringe=True):
    """What one person-month costs across a whole fiscal year.

    A source with covers_fringe off pays base salary only. Tuition remission is left
    alone either way: it is a property of being a graduate student, not of the fund.
    Returns None when there is no salary on file, so a caller can say so rather than
    quietly booking zero.
    """
    c = one("SELECT base_salary, tuition_amount, annual_cost FROM v_person_cost "
            "WHERE person_id=? AND fiscal_year=?", (pid, fiscal_year))
    if not c:
        # beyond what has been entered: project the latest rate forward, as the salary
        # table and every preview already do
        p = _rate_periods(pid, fiscal_year)
        if not p:
            return None
        c = p[-1]
    annual = c["annual_cost"] if covers_fringe else (c["base_salary"] or 0) + (c["tuition_amount"] or 0)
    return (annual or 0) / 12.0


def _rate_periods(pid, fiscal_year):
    """Every rate this person held during a fiscal year, oldest first.

    One entry is the ordinary case. More than one means a raise landed mid-year, and the
    dates are what decide which days it applies to.

    Salary is only entered up to the current fiscal year, so a later year has no rows of
    its own and is PROJECTED by holding the most recent rate flat - the same thing the
    salary table on screen shows, and the same thing the dialog previews. Without it a
    term reaching into next year would be costed at zero for that part and quietly come
    out at half price.
    """
    got = rows("""SELECT effective_from, base_salary, tuition_amount, annual_cost
                  FROM v_person_rate WHERE person_id=? AND fiscal_year=?
                  ORDER BY effective_from""", (pid, fiscal_year))
    if got:
        return got
    near = one("""SELECT fiscal_year FROM v_person_rate WHERE person_id=?
                  ORDER BY ABS(fiscal_year - ?), fiscal_year DESC LIMIT 1""",
               (pid, fiscal_year))
    if not near:
        return []
    # the projected year holds ONE rate - whichever was in force at the end of the year
    # it was carried from - so a mid-year raise does not repeat itself every year after
    carried = rows("""SELECT effective_from, base_salary, tuition_amount, annual_cost
                      FROM v_person_rate WHERE person_id=? AND fiscal_year=?
                      ORDER BY effective_from DESC LIMIT 1""", (pid, near["fiscal_year"]))
    return carried


def _monthly_cost_over(pid, fiscal_year, d0, d1, covers_fringe=True):
    """The monthly rate to charge for a date range, weighted by the days each rate ran.

    A year holding one rate returns exactly that rate, so nothing that predates mid-year
    changes moves at all. A year holding a raise returns the blend actually in force over
    those particular days - not the year's average, which would charge January at a rate
    that only started in March.
    """
    periods = _rate_periods(pid, fiscal_year)
    if not periods:
        return None
    if len(periods) == 1:
        r = periods[0]
        annual = r["annual_cost"] if covers_fringe else (r["base_salary"] or 0) + (r["tuition_amount"] or 0)
        return (annual or 0) / 12.0

    def monthly(r):
        annual = r["annual_cost"] if covers_fringe else (r["base_salary"] or 0) + (r["tuition_amount"] or 0)
        return (annual or 0) / 12.0

    d0, d1 = SPAN.parse_iso(d0), SPAN.parse_iso(d1)
    if not d0 or not d1 or d1 < d0:
        return _monthly_cost(pid, fiscal_year, covers_fringe)
    fy0, fy1 = SPAN.fy_bounds(fiscal_year)
    starts = [(max(SPAN.parse_iso(r["effective_from"]) or fy0, fy0), r) for r in periods]
    starts.sort(key=lambda x: x[0])

    total_days, weighted = 0, 0.0
    for i, (a, r) in enumerate(starts):
        b = starts[i + 1][0] - _dt.timedelta(days=1) if i + 1 < len(starts) else fy1
        lo, hi = max(a, d0), min(b, d1)
        days = (hi - lo).days + 1
        if days <= 0:
            continue
        total_days += days
        weighted += monthly(r) * days
    if not total_days:
        # the range sits entirely before the first rate starts: use the earliest one
        return monthly(starts[0][1])
    return weighted / total_days


def price_slice(pid, cal_year, semester, start, end, covers_fringe=True):
    """Dollars for one semester slice.

    Split by fiscal year first, because that is the grain a raise on the fiscal-year
    boundary lands on and the grain the month figures are defined at. Within each of
    those, the rate is whatever was actually in force on those days - which is the same
    number unless a rate changed partway through the year.
    """
    total, priced = 0.0, False
    for fy, mo, d0, d1 in SPAN.fy_chunks(cal_year, semester, start, end):
        mc = _monthly_cost_over(pid, fy, d0, d1, covers_fringe)
        if mc is None:
            continue
        total += mc * mo
        priced = True
    return round(total, 2) if priced else None


def write_effort_span(body):
    """Create or replace one funding run: a source held over an exact date range.

    The run is stored once, in etl/effort_overrides.json, and expanded here into one
    effort row per semester it touches so the grid, the runway and the audit keep seeing
    the semesters they already understand. Semesters that were edited on their own are
    left alone - that is what detaching means - and the response says how many were
    skipped so the app can tell the user rather than appearing to have ignored them.
    """
    person = (body.get("person") or "").strip()
    code = (body.get("grant_code") or "").strip() or None
    start = (body.get("start_date") or "").strip() or None
    end = (body.get("end_date") or "").strip() or None
    cov = body.get("covers") or "salary"
    cat = body.get("category") or "Salaries & Fringe"

    if not person:
        return {"error": "a person is required"}
    if not code:
        return {"error": "a funding source is required"}
    for label, d in (("start", start), ("end", end)):
        if d and not SPAN.parse_iso(d):
            return {"error": f"{label} date {d!r} is not a date - use YYYY-MM-DD"}
    if not start:
        return {"error": "a start date is required"}
    if end and SPAN.parse_iso(end) < SPAN.parse_iso(start):
        return {"error": "the end date is before the start date"}

    slices = SPAN.expand(start, end)
    if not slices:
        return {"error": "those dates cover no semester"}

    p = one("SELECT id FROM people WHERE display_name=?", (person,))
    if not p:
        return {"error": f"unknown person {person!r}"}
    pid = p["id"]
    g = one("SELECT id, name, unit, covers_fringe FROM grants WHERE code=?", (code,))
    fringe = bool(g["covers_fringe"]) if g else True

    sid = (body.get("id") or "").strip() or "run-" + __import__("uuid").uuid4().hex[:10]

    # settings file first: it is what a rebuild restores from
    cfg = load_json("effort_overrides.json")
    cfg.setdefault("spans", [])
    entry = {"id": sid, "person": person, "grant_code": code, "covers": cov,
             "category": cat, "start_date": start, "end_date": end}
    if body.get("note"):
        entry["note"] = body["note"]
    prev_detached = next((x.get("detached") or [] for x in cfg["spans"]
                          if x.get("id") == sid), [])

    # Which semesters have been deliberately taken out of THIS run. Only a cell the user
    # edited while it was following this run counts - not merely any cell that happens to
    # carry an assignment already, or creating a run over someone's existing funding
    # would silently do nothing at all.
    detached = set(entry.get("detached") or prev_detached)
    entry["detached"] = sorted(detached)
    cfg["spans"] = [x for x in cfg["spans"] if x.get("id") != sid] + [entry]
    save_json("effort_overrides.json", cfg)

    written, skipped, unpriced = 0, [], 0
    with db() as cx:
        cx.execute("DELETE FROM effort WHERE span_id=?", (sid,))
        for sl in slices:
            if f"{sl['cal_year']}-{sl['semester']}" in detached:
                skipped.append(f"{sl['semester']} {sl['cal_year']}")
                continue
            cx.execute("DELETE FROM effort WHERE person_id=? AND cal_year=? AND semester=?"
                       "  AND span_id IS NULL AND COALESCE(grant_code_raw,'')=?",
                       (pid, sl["cal_year"], sl["semester"], code))
            slot = cx.execute("SELECT COALESCE(MAX(fund_slot),0)+1 FROM effort "
                              "WHERE person_id=? AND cal_year=? AND semester=?",
                              (pid, sl["cal_year"], sl["semester"])).fetchone()[0]
            dol = price_slice(pid, sl["cal_year"], sl["semester"],
                              sl["start_date"], sl["end_date"], fringe)
            if dol is None and cov != "supplies":
                unpriced += 1
            mo = sl["months"]
            cx.execute("""INSERT INTO effort(person_id,cal_year,semester,grant_id,grant_code_raw,
                          pm_supplies,pm_salary,salary_fringe,fund_slot,category,covers,
                          start_date,end_date,span_id)
                          VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                       (pid, sl["cal_year"], sl["semester"], g["id"] if g else None, code,
                        mo if cov != "salary" else 0.0,
                        mo if cov != "supplies" else 0.0,
                        0.0 if cov == "supplies" else (dol or 0.0),
                        slot, cat, cov, sl["start_date"], sl["end_date"], sid))
            written += 1

    months = round(sum(x["months"] for x in slices), 2)
    note = f"{person} on {g['name'] if g else code} · {SPAN.describe(start, end)}"
    if skipped:
        note += (f" · {len(skipped)} term(s) left as they are ("
                 + ", ".join(skipped[:3]) + ") - edited on their own")
    if unpriced:
        note += f" · {unpriced} term(s) have no salary on file, so carry $0"
    return {"ok": True, "persisted_to": "etl/effort_overrides.json", "id": sid,
            "terms": written, "skipped": skipped, "months": months,
            "unpriced": unpriced, "saved_note": note}


def delete_effort_span(body):
    """Remove a funding run and every semester slice it generated.

    Semesters that had detached are NOT touched: they stopped being part of the run the
    moment they were edited on their own, and deleting the run should not reach back
    into an assignment the user made by hand.
    """
    sid = (body.get("id") or "").strip()
    if not sid:
        return {"error": "which run?"}
    cfg = load_json("effort_overrides.json")
    before = len(cfg.get("spans") or [])
    cfg["spans"] = [x for x in (cfg.get("spans") or []) if x.get("id") != sid]
    save_json("effort_overrides.json", cfg)
    with db() as cx:
        n = cx.execute("DELETE FROM effort WHERE span_id=?", (sid,)).rowcount
    return {"ok": True, "persisted_to": "etl/effort_overrides.json",
            "removed_terms": n, "removed_config": before - len(cfg["spans"]),
            "saved_note": f"run removed · {n} semester(s) cleared"}


def person_impact(q):
    """What removing this person would affect. Read-only."""
    name = q.get("name", [""])[0]
    p = one("SELECT id, display_name, netid, role, status, source_block_row "
            "FROM people WHERE display_name=?", (name,))
    if not p:
        return {"error": f"unknown person {name!r}"}
    pid = p["id"]
    aliases = [r["alias"] for r in rows("SELECT alias FROM person_aliases WHERE person_id=?", (pid,))]
    tx = one("""SELECT COUNT(*) n, COALESCE(SUM(CASE WHEN ledger_role='canonical' THEN total END),0) amt
                FROM transactions WHERE person_id=?""", (pid,))
    return {
        "person": dict(p),
        "aliases": aliases,
        "orders": tx["n"], "order_dollars": tx["amt"],
        "travel": one("SELECT COUNT(*) n FROM travel WHERE person_id=?", (pid,))["n"],
        "assignments": one("SELECT COUNT(*) n FROM effort WHERE person_id=?", (pid,))["n"],
        "salary_years": one("SELECT COUNT(*) n FROM person_salary WHERE person_id=?", (pid,))["n"],
        "fiscal_note": "salaries are held by fiscal year (1 July - 30 June)",
        "from_spreadsheet": p["source_block_row"] is not None,
        "in_config": any(x["display_name"] == name
                         for x in (load_json("people.json").get("people") or [])),
    }


def add_person(body):
    name = (body.get("display_name") or "").strip()
    if not name:
        return {"error": "a name is required"}
    cfg = load_json("people.json")
    cfg.setdefault("people", [])
    if any(p["display_name"].lower() == name.lower() for p in cfg["people"]):
        return {"error": f"{name!r} already exists"}
    aliases = [a.strip() for a in (body.get("aliases") or "").split(",") if a.strip()]
    entry = {"display_name": name, "netid": (body.get("netid") or None),
             "role": (body.get("role") or None), "confident": True,
             "aliases": sorted(set([name] + aliases + ([body["netid"]] if body.get("netid") else []))),
             "start_date": body.get("start_date") or None,
             "end_date": body.get("end_date") or None}
    cfg["people"].append(entry)
    save_json("people.json", cfg)

    # optional starting salary
    base = body.get("base_salary")
    if base:
        sal = load_json("salaries.json")
        sal.setdefault("people", {})
        y = int(body.get("salary_year") or 2026)
        role_rates = (sal.get("defaults", {}) or {}).get("fringe_rate", {}) or {}
        sal["people"][name] = {"apply_fringe": True,
                               "fringe_rate": float(body.get("fringe_rate")
                                                    or role_rates.get(entry["role"] or "", 0) or 0),
                               "apply_tuition": False, "tuition": 0,
                               "by_year": {str(y): float(base)}}
        save_json("salaries.json", sal)
    return do_reimport() | {"ok": True, "persisted_to": "etl/people.json", "added": name}


def remove_person(body):
    name = body.get("display_name")
    if not body.get("confirm"):
        return {"error": "removal must be confirmed"}
    row = one("SELECT id, source_block_row FROM people WHERE display_name=?", (name,))
    if not row:
        return {"error": f"unknown person {name!r}"}
    cfg = load_json("people.json")
    before = len(cfg.get("people", []))
    entry = next((p for p in cfg.get("people", []) if p["display_name"] == name), None)
    block = row["source_block_row"]
    if entry is None and block is None:
        return {"error": f"{name!r} came from neither etl/people.json nor a salary block, "
                         f"so there is nothing to remove"}
    # Anyone who owns a salary block must have that block suppressed too - otherwise the
    # next import hands it to somebody else and every later block shifts along with it.
    if block is not None:
        ignore = cfg.setdefault("ignore_salary_blocks", [])
        if block not in ignore:
            ignore.append(block)
            ignore.sort()
    cfg["people"] = [p for p in cfg.get("people", []) if p["display_name"] != name]
    entry = entry or {"display_name": name, "aliases": []}
    # stop the importer inventing a placeholder from their old spreadsheet labels
    if body.get("suppress_aliases", True):
        np = cfg.setdefault("not_people", {"aliases": []})
        for a in entry.get("aliases", []) + ([entry.get("netid")] if entry.get("netid") else []):
            if a and a not in np["aliases"]:
                np["aliases"].append(a)
    save_json("people.json", cfg)

    sal = load_json("salaries.json")
    if (sal.get("people") or {}).pop(name, None) is not None:
        save_json("salaries.json", sal)
    eff = load_json("effort_overrides.json")
    n_eff = len(eff.get("assignments", []))
    eff["assignments"] = [a for a in eff.get("assignments", []) if a.get("person") != name]
    if len(eff["assignments"]) != n_eff:
        save_json("effort_overrides.json", eff)

    result = do_reimport()
    # check AFTER the rebuild - before it, the row is still in the database
    gone = not one("SELECT 1 FROM people WHERE display_name=?", (name,))
    note = f"{name} removed" if gone else f"{name} NOT removed - it came back on re-import"
    if gone and block is not None:
        note += f" (salary block row {block} suppressed)"
    return result | {"ok": gone, "removed": name if gone else None,
                     "error": None if gone else note,
                     "persisted_to": "etl/people.json",
                     "suppressed_block": block,
                     "verified_gone": gone,
                     "saved_note": note,
                     "people_before": before, "people_after": len(cfg["people"])}


def write_salary(body):
    """Edit one person's salary settings, and optionally one year's base salary."""
    cfg = load_json("salaries.json")
    cfg.setdefault("people", {})
    name = body["person"]
    spec = cfg["people"].setdefault(name, {"apply_fringe": True, "fringe_rate": 0.0,
                                           "apply_tuition": False, "tuition_rate": 0.0,
                                           "tuition_off": [], "by_year": {}})
    for k, cast in (("fringe_rate", float), ("tuition_rate", float)):
        if body.get(k) not in (None, ""):
            spec[k] = cast(body[k])
    # fiscal years in which tuition is not charged for this person
    if "tuition_off" in body:
        spec["tuition_off"] = sorted({str(int(y)) for y in (body["tuition_off"] or [])})
    for k in ("apply_fringe", "apply_tuition"):
        if k in body:
            spec[k] = bool(body[k])
    spec.setdefault("by_year", {})
    # A year is stored as a bare number when it uses the person's default rates, and as
    # an object when that year overrides them - keeps the common case readable.
    for y, entry in (body.get("by_year") or {}).items():
        key = str(int(y))
        if entry in (None, ""):
            spec["by_year"].pop(key, None)
            continue
        # A year may carry several rates, each starting on an exact date - a raise that
        # lands mid-year. Stored as a list; the first entry runs from the start of the
        # fiscal year unless it says otherwise.
        if isinstance(entry, list):
            changes = []
            for e in entry:
                if not isinstance(e, dict) or e.get("base") in (None, ""):
                    continue
                rec = {"base": float(e["base"])}
                frm = (e.get("from") or "").strip()
                if frm:
                    if not re.fullmatch(r"\d{4}-\d{2}-\d{2}", frm):
                        return {"error": f"{key}: {frm!r} is not a date - use YYYY-MM-DD"}
                    try:
                        _dt.date.fromisoformat(frm)
                    except ValueError:
                        return {"error": f"{key}: {frm} is not a real date"}
                    rec["from"] = frm
                for k in ("fringe_rate", "tuition_rate"):
                    if e.get(k) not in (None, ""):
                        rec[k] = float(e[k])
                for k in ("apply_fringe", "apply_tuition"):
                    if k in e:
                        rec[k] = bool(e[k])
                changes.append(rec)
            if not changes:
                spec["by_year"].pop(key, None)
                continue
            dated = [c for c in changes if c.get("from")]
            if len({c["from"] for c in dated}) != len(dated):
                return {"error": f"{key}: two rate changes start on the same date"}
            changes.sort(key=lambda c: c.get("from") or "")
            # one rate with no date is just an ordinary year; keep the simple shape
            spec["by_year"][key] = changes[0]["base"] if (
                len(changes) == 1 and set(changes[0]) == {"base"}) else (
                changes[0] if len(changes) == 1 else changes)
            continue
        if isinstance(entry, dict):
            base = entry.get("base")
            if base in (None, ""):
                spec["by_year"].pop(key, None)
                continue
            rec = {"base": float(base)}
            for k in ("fringe_rate", "tuition_rate"):
                if entry.get(k) not in (None, ""):
                    rec[k] = float(entry[k])
            for k in ("apply_fringe", "apply_tuition"):
                if k in entry:
                    rec[k] = bool(entry[k])
            # collapse to a plain number when it matches the person's defaults
            same = (abs(rec.get("fringe_rate", spec.get("fringe_rate", 0)) - (spec.get("fringe_rate") or 0)) < 1e-9
                    and abs(rec.get("tuition_rate", spec.get("tuition_rate", 0)) - (spec.get("tuition_rate") or 0)) < 1e-9
                    and rec.get("apply_fringe", spec.get("apply_fringe", True)) == spec.get("apply_fringe", True)
                    and rec.get("apply_tuition", spec.get("apply_tuition", False)) == spec.get("apply_tuition", False))
            spec["by_year"][key] = rec["base"] if same else rec
        else:
            spec["by_year"][key] = float(entry)
    if body.get("notes") is not None:
        spec["notes"] = body["notes"] or None
    save_json("salaries.json", cfg)

    with db() as cx:
        row = cx.execute("SELECT id, role FROM people WHERE display_name=?", (name,)).fetchone()
        if not row:
            return {"error": f"unknown person {name!r}"}
        pid, role = row[0], row[1]
        if role not in ("grad", "tbh"):
            # tuition is a graduate-student concept; do not let it linger in the config
            spec["apply_tuition"] = False
            spec["tuition_rate"] = 0.0
            for k, v in list(spec.get("by_year", {}).items()):
                if isinstance(v, dict):
                    v.pop("apply_tuition", None); v.pop("tuition_rate", None)
            save_json("salaries.json", cfg)
        cx.execute("DELETE FROM person_salary WHERE person_id=?", (pid,))
        cx.execute("DELETE FROM person_salary_fy WHERE person_id=?", (pid,))
        off = {str(x) for x in (spec.get("tuition_off") or [])}
        # Salary is entered up to the CURRENT fiscal year; anything later is projected
        # rather than stored. The importer applies this same cut, and the database has to
        # come out the same whether it was written here or rebuilt from the file - so the
        # rule lives in both places rather than only in the one that runs less often.
        p_start = one("SELECT start_date FROM people WHERE id=?", (pid,))
        limit = current_fiscal_year()
        start_fy = SPAN.fy_of(p_start["start_date"]) if p_start and p_start["start_date"] else None
        if start_fy and start_fy > limit:
            limit = start_fy
        years = [int(y) for y in spec["by_year"]]
        if years and not any(y <= limit for y in years):
            limit = min(years)          # keep one year as the projection base
        n_changes = 0
        for y, entry in spec["by_year"].items():
            if int(y) > limit:
                continue
            fy_begin = str(SPAN.fy_bounds(int(y))[0])
            # A year is one rate, or several starting on exact dates. The first runs from
            # the start of the fiscal year unless it says otherwise.
            for e in (entry if isinstance(entry, list) else [entry]):
                e = e if isinstance(e, dict) else {"base": e}
                b = e.get("base")
                fr = e.get("fringe_rate", spec.get("fringe_rate") or 0)
                tr = e.get("tuition_rate", spec.get("tuition_rate") or 0)
                af = e.get("apply_fringe", spec.get("apply_fringe", True))
                at = e.get("apply_tuition", spec.get("apply_tuition", False)) and str(y) not in off
                eff = (e.get("from") or "").strip() or fy_begin
                if eff != fy_begin:
                    n_changes += 1
                cx.execute("""INSERT OR REPLACE INTO person_salary
                              (person_id,fiscal_year,effective_from,base_salary,fringe_rate,
                               apply_fringe,tuition_rate,apply_tuition,notes)
                              VALUES(?,?,?,?,?,?,?,?,?)""",
                           (pid, int(y), eff, float(b or 0), float(fr or 0), 1 if af else 0,
                            float(tr or 0), 1 if at else 0, spec.get("notes")))
        _rebuild_salary_years(cx, pid)
    kept = sum(1 for y in spec["by_year"] if int(y) <= limit)
    return {"ok": True, "persisted_to": "etl/salaries.json", "years": kept,
            "rate_changes": n_changes,
            "saved_note": (f"{kept} year(s) through {SPAN.fy_label(limit)}"
                           + (f", {n_changes} mid-year rate change(s)" if n_changes else "")
                           + (f" · later years projected" if len(spec["by_year"]) > kept else ""))}


def _rebuild_salary_years(cx, pid):
    """Collapse one person's dated rates into the per-year table.

    The same day-weighting the importer does - see build_salary_years in etl/extract.py.
    It is repeated here rather than shared because the app writes straight to the database
    for speed, and a salary edit should not have to re-parse two spreadsheets. The two are
    checked against each other by rebuilding: a re-import must reproduce this exactly.
    """
    cx.execute("DELETE FROM person_salary_fy WHERE person_id=?", (pid,))
    got = cx.execute(
        """SELECT fiscal_year, effective_from, base_salary, fringe_rate, apply_fringe,
                  tuition_rate, apply_tuition, notes
             FROM person_salary WHERE person_id=? ORDER BY fiscal_year, effective_from""",
        (pid,)).fetchall()
    by = {}
    for r in got:
        by.setdefault(r[0], []).append(r)
    for fy, group in by.items():
        fy0, fy1 = SPAN.fy_bounds(fy)
        starts = sorted((max(SPAN.parse_iso(r[1]) or fy0, fy0), r) for r in group)
        acc = {"base": 0.0, "fringe": 0.0, "tuition": 0.0, "af": 0.0, "at": 0.0}
        total = 0
        for i, (d0, r) in enumerate(starts):
            d1 = starts[i + 1][0] - _dt.timedelta(days=1) if i + 1 < len(starts) else fy1
            days = (min(d1, fy1) - d0).days + 1
            if days <= 0:
                continue
            total += days
            acc["base"] += (r[2] or 0) * days
            acc["fringe"] += (r[3] or 0) * days
            acc["af"] += (1 if r[4] else 0) * days
            acc["tuition"] += (r[5] or 0) * days
            acc["at"] += (1 if r[6] else 0) * days
        if not total:
            total, r = 1, starts[0][1]
            acc = {"base": r[2] or 0, "fringe": r[3] or 0, "af": 1 if r[4] else 0,
                   "tuition": r[5] or 0, "at": 1 if r[6] else 0}
        cx.execute(
            """INSERT INTO person_salary_fy
               (person_id,fiscal_year,base_salary,fringe_rate,apply_fringe,
                tuition_rate,apply_tuition,rate_periods,notes)
               VALUES(?,?,?,?,?,?,?,?,?)""",
            (pid, fy, round(acc["base"] / total, 4), round(acc["fringe"] / total, 8),
             1 if acc["af"] / total >= 0.5 else 0,
             round(acc["tuition"] / total, 8),
             1 if acc["at"] / total >= 0.5 else 0,
             len(starts), group[0][7]))


# The snapshots the Sheets dialog can point at a Google Sheet. Only the orders log: the
# Grants Management workbook is private, is exported by hand, and offering a link field
# for it would suggest a link could be set when none can work.
SHEET_FILES = [
    ("orders", "Lab Orders", "data/raw/orders_snapshot.xlsx"),
]


def sheet_id_of(text):
    """Pull the sheet id out of whatever was pasted.

    People paste the whole address bar, so accept a full URL as readily as a bare id.
    Returns (id, problem) - the problem being a sentence to show, not an exception, since
    a mistyped link is an ordinary thing to do and not an error condition.
    """
    t = (text or "").strip()
    if not t:
        return None, None
    m = re.search(r"/spreadsheets/d/([A-Za-z0-9_-]{20,})", t)
    if m:
        return m.group(1), None
    if re.fullmatch(r"[A-Za-z0-9_-]{20,}", t):
        return t, None
    if "docs.google.com" in t:
        return None, ("that is a Google Docs link but not a spreadsheet one - open the sheet "
                      "and copy the address, which looks like "
                      "docs.google.com/spreadsheets/d/…")
    return None, ("that does not look like a Google Sheets link or id - paste the address "
                  "of the sheet, or just the long id from the middle of it")


def check_sheet(sheet_id, timeout=30):
    """Can this sheet be pulled without credentials, and is it really a workbook?

    Answered before anything is saved, because the failure that matters - a sheet that is
    not link-shared - comes back as a perfectly valid HTML login page rather than an
    error, and would otherwise be discovered only later as a corrupt import.
    """
    import urllib.request, zipfile, io
    url = f"https://docs.google.com/spreadsheets/d/{sheet_id}/export?format=xlsx"
    try:
        with urllib.request.urlopen(url, timeout=timeout) as r:
            data = r.read()
    except Exception as e:
        return {"ok": False, "reason": f"could not reach it: {e}"}
    try:
        zipfile.ZipFile(io.BytesIO(data)).namelist()
        import openpyxl
        tabs = openpyxl.load_workbook(io.BytesIO(data), read_only=True).sheetnames
    except Exception:
        return {"ok": False, "reason": ("it answered, but not with a spreadsheet - the sheet is "
                                        "probably not link-shared. Set it to 'anyone with the "
                                        "link can view', or leave this one to be exported by hand.")}
    return {"ok": True, "bytes": len(data), "tabs": tabs[:40], "tab_count": len(tabs)}


def api_sources():
    """The sheets the app pulls from, and how each one is doing."""
    import datetime as _dt
    cfg = load_json("sources.json")
    by_file = {s.get("file"): s for s in (cfg.get("sources") or [])}
    out = []
    for key, label, relpath in SHEET_FILES:
        src = by_file.get(relpath) or {}
        path = os.path.join(ROOT, relpath)
        mt = os.path.getmtime(path) if os.path.exists(path) else None
        sid = src.get("sheet_id")
        out.append({
            "key": src.get("key") or key,
            "name": src.get("name") or label,
            "file": relpath,
            "sheet_id": sid,
            "url": f"https://docs.google.com/spreadsheets/d/{sid}/edit" if sid else None,
            "fetchable": bool(src.get("fetchable")),
            "note": src.get("note"),
            "configured": bool(src),
            "snapshot_exists": mt is not None,
            "taken": _dt.datetime.fromtimestamp(mt).strftime("%Y-%m-%d %H:%M") if mt else None,
            "age_hours": round((_dt.datetime.now().timestamp() - mt) / 3600, 1) if mt else None,
        })
    # anything configured that is not one of the two known snapshots still gets shown
    for src in (cfg.get("sources") or []):
        if src.get("file") in {f for _, _, f in SHEET_FILES}:
            continue
        out.append({"key": src.get("key"), "name": src.get("name"), "file": src.get("file"),
                    "sheet_id": src.get("sheet_id"),
                    "url": (f"https://docs.google.com/spreadsheets/d/{src['sheet_id']}/edit"
                            if src.get("sheet_id") else None),
                    "fetchable": bool(src.get("fetchable")), "note": src.get("note"),
                    "configured": True, "snapshot_exists": False, "taken": None,
                    "age_hours": None})
    return {"sources": out,
            "privacy": ("A link-shared sheet id is effectively a password to the lab's order "
                        "log. It is stored in etl/sources.json, which is in the repository - "
                        "keep that repository private.")}


def write_sources(body):
    """Point a snapshot at a Google Sheet, or stop pulling one.

    The link is checked before it is saved when the sheet is meant to be pulled: a sheet
    that is not link-shared answers with a login page, and finding that out now is far
    better than finding it out as a failed import later.
    """
    key = (body.get("key") or "").strip()
    if not key:
        return {"error": "which sheet?"}
    known = {k: (label, path) for k, label, path in SHEET_FILES}
    cfg = load_json("sources.json")
    cfg.setdefault("sources", [])

    existing = next((s for s in cfg["sources"] if s.get("key") == key), None)
    if not existing and key not in known:
        return {"error": f"unknown sheet {key!r}"}

    raw = body.get("url", None)
    sid = existing.get("sheet_id") if existing else None
    if raw is not None:
        sid, problem = sheet_id_of(raw)
        if problem:
            return {"error": problem}

    fetchable = bool(body.get("fetchable", existing.get("fetchable") if existing else False))
    if fetchable and not sid:
        return {"error": "give it a link before asking the app to pull it"}

    checked = None
    if sid and fetchable and not body.get("skip_check"):
        checked = check_sheet(sid)
        if not checked["ok"]:
            return {"error": checked["reason"], "checked": checked}

    if not sid:
        # no link: stop pulling it, but keep the file being read from data/raw
        if existing:
            cfg["sources"] = [s for s in cfg["sources"] if s.get("key") != key]
        save_json("sources.json", cfg)
        return {"ok": True, "persisted_to": "etl/sources.json",
                "saved_note": f"{key}: no link set — export it by hand into data/raw/"}

    label, relpath = known.get(key, (body.get("name") or key,
                                     existing.get("file") if existing else None))
    entry = existing or {"key": key, "file": relpath}
    entry["name"] = (body.get("name") or entry.get("name") or label)
    entry["sheet_id"] = sid
    entry["file"] = entry.get("file") or relpath
    entry["fetchable"] = fetchable
    if body.get("note") is not None:
        entry["note"] = body["note"] or None
    elif fetchable and not entry.get("note"):
        entry["note"] = "link-readable, so it pulls automatically"
    if not existing:
        cfg["sources"].append(entry)
    save_json("sources.json", cfg)

    note = f"{entry['name']}: link set"
    if checked:
        note += f" · reachable, {checked['tab_count']} tab(s)"
    elif not fetchable:
        note += " · not pulled automatically"
    return {"ok": True, "persisted_to": "etl/sources.json", "checked": checked,
            "sheet_id": sid, "saved_note": note}


def test_source(body):
    """Try a link without saving it."""
    sid, problem = sheet_id_of(body.get("url"))
    if problem:
        return {"ok": False, "reason": problem}
    if not sid:
        return {"ok": False, "reason": "nothing to test"}
    r = check_sheet(sid)
    r["sheet_id"] = sid
    return r


def fetch_sources():
    """Pull each snapshot that can be fetched without credentials.

    A private sheet returns an HTML error page, so the bytes are validated as a real
    workbook before anything is overwritten - a good snapshot is never replaced by an
    error page.
    """
    import shutil, urllib.request, zipfile, io
    cfg = load_json("sources.json")
    results = []
    for src in (cfg.get("sources") or []):
        path = os.path.join(ROOT, src["file"])
        before = os.path.getmtime(path) if os.path.exists(path) else None
        entry = {"key": src["key"], "name": src["name"], "file": src["file"],
                 "was": before, "status": None, "detail": ""}
        if not src.get("fetchable"):
            entry["status"] = "manual"
            entry["detail"] = src.get("note") or "not fetchable without credentials"
            results.append(entry)
            continue
        url = f"https://docs.google.com/spreadsheets/d/{src['sheet_id']}/export?format=xlsx"
        try:
            with urllib.request.urlopen(url, timeout=60) as r:
                data = r.read()
        except Exception as e:
            entry["status"] = "failed"
            entry["detail"] = f"download failed: {e}"
            results.append(entry)
            continue
        # must be a real workbook, not a login page
        try:
            zipfile.ZipFile(io.BytesIO(data)).namelist()
            import openpyxl
            openpyxl.load_workbook(io.BytesIO(data), read_only=True).sheetnames
        except Exception:
            entry["status"] = "failed"
            entry["detail"] = ("the response was not a workbook - the sheet is probably private. "
                               "Export it by hand into data/raw/.")
            results.append(entry)
            continue
        if os.path.exists(path):
            shutil.copy2(path, path + ".bak")
        with open(path, "wb") as f:
            f.write(data)
        entry["status"] = "pulled"
        entry["detail"] = f"{len(data):,} bytes"
        entry["now"] = os.path.getmtime(path)
        results.append(entry)
    return results


def api_snapshots():
    """How old each snapshot is."""
    import datetime as _dt
    cfg = load_json("sources.json")
    out = []
    for src in (cfg.get("sources") or []):
        path = os.path.join(ROOT, src["file"])
        mt = os.path.getmtime(path) if os.path.exists(path) else None
        out.append({"key": src["key"], "name": src["name"], "file": src["file"],
                    "fetchable": bool(src.get("fetchable")), "note": src.get("note"),
                    "taken": _dt.datetime.fromtimestamp(mt).strftime("%Y-%m-%d %H:%M") if mt else None,
                    "age_hours": round((_dt.datetime.now().timestamp() - mt) / 3600, 1) if mt else None})
    return {"snapshots": out}


def do_refresh(body=None):
    """Pull what can be pulled, then rebuild."""
    pulled = fetch_sources()
    r = do_reimport()
    ok = [p for p in pulled if p["status"] == "pulled"]
    manual = [p for p in pulled if p["status"] == "manual"]
    failed = [p for p in pulled if p["status"] == "failed"]
    n_tx = one("SELECT COUNT(*) n FROM transactions WHERE ledger_role='canonical'")["n"]
    bits = []
    if ok:
        bits.append("pulled " + ", ".join(p["name"] for p in ok))
    if failed:
        bits.append("FAILED: " + "; ".join(f"{p['name']} - {p['detail']}" for p in failed))
    bits.append(f"{n_tx:,} order lines")
    _done = set(load_json("issues.json").get("dismissed") or [])
    n_new = sum(1 for x in rows("SELECT key FROM issues") if x["key"] not in _done)
    if n_new:
        bits.append(f"{n_new} to look at on Data issues")
    return r | {"sources": pulled, "pulled": len(ok), "failed": len(failed),
                "new_issues": n_new, "saved_note": " · ".join(bits)}


# Files that hold your work. Everything else in the repo is code.
DATA_PATHS = ["etl", "data/raw"]
_GITC = {"at": 0.0, "val": None}


def _git(*args, timeout=25):
    return subprocess.run(("git",) + args, cwd=ROOT, capture_output=True, text=True,
                          timeout=timeout)


def git_status(max_age=3.0):
    """What is not yet recorded in git. Cached briefly: the page asks often."""
    import time
    if not os.path.isdir(os.path.join(ROOT, ".git")):
        return {"repo": False, "dirty": 0, "files": [], "branch": None,
                "ahead": 0, "remote": False, "last": None}
    now = time.monotonic()
    if _GITC["val"] is not None and now - _GITC["at"] < max_age:
        return _GITC["val"]
    out = {"repo": True}
    try:
        st = _git("status", "--porcelain", "--", *DATA_PATHS)
        files = [l[3:].strip() for l in st.stdout.splitlines() if l.strip()]
        out["files"] = files
        out["dirty"] = len(files)
        out["branch"] = (_git("rev-parse", "--abbrev-ref", "HEAD").stdout or "").strip() or None
        out["remote"] = bool((_git("remote").stdout or "").strip())
        ahead = _git("rev-list", "--count", "@{u}..HEAD").stdout.strip()
        out["ahead"] = int(ahead) if ahead.isdigit() else 0
        out["last"] = (_git("log", "-1", "--format=%h %s").stdout or "").strip() or None
    except Exception as e:
        dlog("GIT-STATUS-FAIL", str(e)[:200])
        out.setdefault("files", [])
        out.setdefault("dirty", 0)
    _GITC["val"] = out
    _GITC["at"] = now
    return out


def repo_privacy():
    """Whether this copy is at risk of publishing the lab's data.

    The app accumulates salaries, netIDs and a link-shared sheet id, and commits them for
    you. That is fine in a private repository and serious in a public one, and the person
    most likely to get it wrong is someone who cloned this from a public copy and pushed
    it somewhere without thinking about it.

    Judged from local evidence only - is there a remote, and is there anything personal
    yet. Nothing is sent anywhere to work this out; the optional check below is the only
    thing that talks to GitHub, and only when it is asked to.
    """
    st = git_status()
    url = ""
    if st.get("repo"):
        url = (_git("remote", "get-url", "origin").stdout or "").strip()
    people = one("SELECT COUNT(*) n FROM people WHERE netid IS NOT NULL")["n"]
    salaries = one("SELECT COUNT(*) n FROM person_salary")["n"]
    sheets = len((load_json("sources.json") or {}).get("sources") or [])
    holds = []
    if people:
        holds.append(f"{people} netID(s)")
    if salaries:
        holds.append(f"{salaries} salary record(s)")
    if sheets:
        holds.append("a link-shared sheet id")

    host, slug = None, None
    m = re.search(r"(?:github\.com[:/])([^/\s]+/[^/\s]+?)(?:\.git)?$", url)
    if m:
        host, slug = "github", m.group(1)
    return {
        "repo": bool(st.get("repo")),
        "has_remote": bool(st.get("remote")),
        "remote": url or None,
        "host": host, "slug": slug,
        "holds": holds,
        "sensitive": bool(holds),
        "acknowledged": bool((load_json("app.json") or {}).get("repo_privacy_ack")),
    }


def check_repo_public(body=None):
    """Ask GitHub whether this repository is readable without credentials.

    Only ever run when asked. An unauthenticated request that SUCCEEDS is proof the
    repository is public - there is no ambiguity in that direction. A 404 means it is
    private or does not exist, which are indistinguishable from out here and are reported
    as such rather than as a clean bill of health.

    The only thing sent is the owner/name already written in your git remote.
    """
    import urllib.request, urllib.error
    info = repo_privacy()
    if not info["slug"]:
        return {"known": False,
                "detail": "the remote is not a GitHub URL, so this cannot be checked from here"}
    try:
        req = urllib.request.Request(f"https://api.github.com/repos/{info['slug']}",
                                     headers={"Accept": "application/vnd.github+json",
                                              "User-Agent": "grants-management"})
        with urllib.request.urlopen(req, timeout=15) as r:
            data = json.loads(r.read().decode())
        return {"known": True, "public": not data.get("private", False),
                "slug": info["slug"],
                "detail": ("ANYONE CAN READ THIS REPOSITORY. Make it private now: "
                           "Settings - General - Danger Zone - Change visibility."
                           if not data.get("private", False)
                           else "GitHub reports it as private.")}
    except urllib.error.HTTPError as e:
        if e.code == 404:
            return {"known": True, "public": False, "slug": info["slug"],
                    "detail": ("Not readable without credentials, which means it is private "
                               "or does not exist. That is the answer you want.")}
        return {"known": False, "detail": f"GitHub answered {e.code}"}
    except Exception as e:
        return {"known": False, "detail": f"could not reach GitHub: {e}"}


def ack_repo_privacy(body):
    """Record that the warning has been read, so it stops appearing."""
    cfg = load_json("app.json") or {}
    cfg["repo_privacy_ack"] = bool((body or {}).get("acknowledged", True))
    save_json("app.json", cfg)
    return {"ok": True, "persisted_to": "etl/app.json",
            "acknowledged": cfg["repo_privacy_ack"],
            "saved_note": "noted — the private-repository warning will stay hidden"}


def api_git():
    return git_status(max_age=0.0)


def write_git_commit(body):
    """Record everything that has changed since the last save, and push if there is a
    remote. Nothing else in this app ever commits - that is the point of the button."""
    if not os.path.isdir(os.path.join(ROOT, ".git")):
        return {"error": "this folder is not a git repository"}
    st = git_status(max_age=0.0)
    msg = (body or {}).get("message") or ""
    msg = msg.strip()[:200]
    if not st["dirty"] and not st.get("ahead"):
        return {"ok": True, "committed": False, "pushed": False,
                "saved_note": "nothing to save", "git": st}
    committed = False
    if st["dirty"]:
        if not msg:
            names = sorted({f.split("/")[-1].replace(".json", "") for f in st["files"]})
            shown = ", ".join(names[:4]) + (f" +{len(names) - 4} more" if len(names) > 4 else "")
            msg = f"Lab data: {shown}"
        # Commit the index, not a pathspec: `git commit -- <paths>` re-reads the working
        # tree and so cannot see a staged deletion. Anything staged outside the data paths
        # is put back, so pressing Save never commits code by accident.
        _git("add", "-A", "--", *DATA_PATHS)
        staged = [l.strip() for l in
                  _git("diff", "--cached", "--name-only").stdout.splitlines() if l.strip()]
        foreign = [f for f in staged
                   if not any(f == p or f.startswith(p + "/") for p in DATA_PATHS)]
        if foreign:
            _git("reset", "-q", "--", *foreign)
        if not [f for f in staged if f not in foreign]:
            return {"ok": True, "committed": False, "pushed": False,
                    "saved_note": "nothing to save", "git": git_status(max_age=0.0)}
        r = _git("commit", "-q", "-m", msg)
        if r.returncode:
            return {"error": ((r.stderr or r.stdout).strip() or "git commit failed")[:300]}
        committed = True
    pushed, push_note = False, ""
    if st.get("remote"):
        p = _git("push", "-q")
        if p.returncode:
            push_note = ((p.stderr or p.stdout).strip() or "push failed").splitlines()[-1][:160]
        else:
            pushed = True
    after = git_status(max_age=0.0)
    note = ("saved" if committed else "already committed")
    if pushed:
        note += " and pushed"
    elif st.get("remote"):
        note += f" locally - push failed: {push_note}"
    else:
        note += " locally - no remote set"
    _GITC["val"] = None
    return {"ok": True, "committed": committed, "pushed": pushed,
            "message": msg, "saved_note": note, "git": after}


def do_reimport():
    with LOCK:
        r = subprocess.run([sys.executable, os.path.join(ROOT, "etl", "extract.py"),
                            "--db", DB],
                           capture_output=True, text=True, cwd=ROOT)
        subprocess.run([sys.executable, os.path.join(ROOT, "analysis", "report_issues.py")],
                       capture_output=True, text=True, cwd=ROOT)
    return {"ok": r.returncode == 0, "stdout": r.stdout, "stderr": r.stderr[-4000:]}


ROUTES_GET = {
    "/api/overview": lambda q: api_overview(),
    "/api/runway": lambda q: api_runway(q.get("mode", ["commitments"])[0]),
    "/api/people": lambda q: api_people(),
    "/api/orders": lambda q: api_orders(q.get("q", [""])[0], int(q.get("limit", ["300"])[0])),
    "/api/issues": lambda q: api_issues(),
    "/api/supplies": lambda q: api_supplies(),
    "/api/equipment": lambda q: api_equipment(),
    "/api/analysis": lambda q: api_analysis(q.get("basis", ["fiscal"])[0],
                                            q.get("year", [None])[0],
                                            q.get("grant", ["all"])[0]),
    "/api/corefac": lambda q: api_corefac(q.get("grant", ["all"])[0]),
    "/api/travel": lambda q: api_travel(),
    "/api/routing": lambda q: api_routing(q.get("category", [None])[0],
                                          float(q.get("amount", ["0"])[0] or 0)),
    "/api/calendar": lambda q: api_calendar(),
    "/api/build": lambda q: {"build": build_id(), "git": git_status()},
    "/api/git": lambda q: api_git(),
    "/api/repo/privacy": lambda q: repo_privacy(),
    "/api/pos": lambda q: api_pos(),
    "/api/snapshots": lambda q: api_snapshots(),
    "/api/sources": lambda q: api_sources(),
    "/api/audit": lambda q: api_audit(q.get("fund", [None])[0]),
    "/api/person/impact": person_impact,
    "/api/grant/impact": grant_impact,
}
def client_log(body):
    dlog("CLIENT-ERROR", f"{body.get('message')}  @{body.get('where')}  {body.get('stack','')[:300]}")
    return {"ok": True}


ROUTES_POST = {
    "/api/clientlog": client_log,
    "/api/grant": write_grant,
    "/api/travel/save": write_travel,
    "/api/travel/remove": remove_travel,
    "/api/grant/add": add_grant,
    "/api/grant/remove": remove_grant,
    "/api/person": write_person,
    "/api/salary": write_salary,
    "/api/supply_rates": write_supply_rates,
    "/api/grant_budget": write_grant_budget,
    "/api/person/add": add_person,
    "/api/person/remove": remove_person,
    "/api/effort": write_effort,
    "/api/effort/save_all": write_effort_save_all,
    "/api/effort/span": write_effort_span,
    "/api/effort/span/remove": delete_effort_span,
    "/api/reimport": lambda b: do_reimport(),
    "/api/issues/dismiss": write_issue_dismiss,
    "/api/calendar": write_calendar,
    "/api/runway/tracked": write_runway_tracked,
    "/api/po": write_po,
    "/api/po/remove": remove_po,
    "/api/po/money": write_po_money,
    "/api/po/money/remove": remove_po_money,
    "/api/po/ignore": write_po_ignore,
    "/api/scenario": write_scenario,
    "/api/git/commit": write_git_commit,
    "/api/repo/check": check_repo_public,
    "/api/repo/ack": ack_repo_privacy,
    "/api/equipment": write_equipment,
    "/api/equipment/assign": write_equipment_assign,
    "/api/equipment/add": write_equipment_add,
    "/api/equipment/remove": write_equipment_remove,
    "/api/sources": write_sources,
    "/api/sources/test": test_source,
    "/api/refresh": do_refresh,
    "/api/audit/decide": write_audit_decide,
    "/api/audit/link": write_audit_link,
    "/api/audit/upload": write_audit_upload,
    "/api/audit/forget": write_audit_forget,
    "/api/audit/balance": write_audit_balance,
}


class Handler(BaseHTTPRequestHandler):
    def log_message(self, *a):
        pass

    def _send(self, code, body, ctype="application/json"):
        b = body if isinstance(body, bytes) else json.dumps(body, default=str).encode()
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(b)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(b)

    def _scenario_from_query(self, q):
        """?pending=1 or 0 overrides the saved what-if setting for this request only."""
        v = (q.get("pending") or [None])[0]
        set_scenario_for_request(None if v is None else v not in ("0", "false", ""))

    def do_GET(self):
        u = urllib.parse.urlparse(self.path)
        path, q = u.path, urllib.parse.parse_qs(u.query)
        self._scenario_from_query(q)
        if path in ("/", "/index.html"):
            dlog("PAGE-LOAD", f"served build {build_id()} to {self.headers.get('User-Agent','?')[:60]}")
        try:
            if path in ROUTES_GET:
                return self._send(200, ROUTES_GET[path](q))
            m = re.fullmatch(r"/api/grant/(.+)", path)
            if m:
                return self._send(200, api_grant(urllib.parse.unquote(m.group(1)),
                                                 q.get("years", ["fiscal"])[0]))
            fn = "index.html" if path in ("/", "") else path.lstrip("/")
            fp = os.path.normpath(os.path.join(WEB, fn))
            if not fp.startswith(WEB) or not os.path.isfile(fp):
                return self._send(404, {"error": "not found"})
            ctype = {"html": "text/html; charset=utf-8", "js": "text/javascript",
                     "css": "text/css", "svg": "image/svg+xml"}.get(fn.rsplit(".", 1)[-1], "text/plain")
            data = open(fp, "rb").read()
            if fn.endswith(".html"):
                data = data.replace(b"__BUILD__", build_id().encode())
            return self._send(200, data, ctype)
        except Exception as e:
            import traceback
            traceback.print_exc()
            return self._send(500, {"error": str(e)})

    def do_POST(self):
        u = urllib.parse.urlparse(self.path)
        if u.path not in ROUTES_POST:
            dlog("POST-404", u.path)
            return self._send(404, {"error": "not found"})
        try:
            n = int(self.headers.get("Content-Length") or 0)
            raw = self.rfile.read(n) or b"{}"
            body = json.loads(raw)
            if u.path != "/api/clientlog":
                dlog("POST", f"{u.path}  <- {raw.decode('utf-8', 'replace')[:600]}")
            result = ROUTES_POST[u.path](body)
            if u.path != "/api/clientlog":
                dlog("POST-OK", f"{u.path}  -> {json.dumps(result, default=str)[:400]}")
            return self._send(200, result)
        except Exception as e:
            import traceback
            dlog("POST-FAIL", f"{u.path}  !! {e}\n{traceback.format_exc()}")
            traceback.print_exc()
            return self._send(500, {"error": str(e)})


def db_predates_schema():
    """True when this machine's database was built from a different db/schema.sql.

    The database never syncs between machines - each builds its own - so a schema change
    arrives as code long before it reaches the database sitting next to it. Reading a
    table that the build has not heard of fails at the point of use, which reaches you as
    a tab that will not draw rather than as anything about the schema.

    A database built before this check existed has no `db_build` at all; that counts as
    out of date too, since there is no way to tell what it was built from.
    """
    want = SETTINGS.schema_hash()
    if not want:
        return False                       # no schema file to compare against
    try:
        with db() as cx:
            got = cx.execute("SELECT schema_hash FROM db_build WHERE id=1").fetchone()
    except sqlite3.Error:
        return True
    return not got or got["schema_hash"] != want


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--port", type=int, default=8000)
    ap.add_argument("--no-browser", action="store_true")
    a = ap.parse_args()
    if not os.path.exists(DB):
        print(f"no database at {DB} yet - building it...")
        do_reimport()
    elif db_predates_schema():
        print("db/schema.sql has changed since this machine built its database"
              " - rebuilding it...")
        r = do_reimport()
        if not r["ok"]:
            print(r["stderr"] or "the rebuild failed", file=sys.stderr)
            print("serving the old database anyway; expect tabs that will not draw",
                  file=sys.stderr)
        elif db_predates_schema():
            # the two sides disagree about the fingerprint rather than about the schema,
            # so say so once instead of rebuilding on every launch from here on
            print("warning: the rebuild left the schema stamp unchanged - the check in"
                  " db_predates_schema() and the stamp written by etl/extract.py have"
                  " drifted apart", file=sys.stderr)
    url = f"http://localhost:{a.port}"
    print(f"{app_settings()['lab_name']} grants management -> {url}   (ctrl-C to stop)")
    # a Codespace has no browser to open, and its port is forwarded for you
    if not a.no_browser and not os.environ.get("CODESPACES"):
        threading.Timer(0.6, lambda: webbrowser.open(url)).start()
    ThreadingHTTPServer(("127.0.0.1", a.port), Handler).serve_forever()


if __name__ == "__main__":
    main()
