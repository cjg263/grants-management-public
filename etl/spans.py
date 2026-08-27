#!/usr/bin/env python3
"""
The calendar: terms, fiscal years, and turning a date range into either.

Two grains meet here. A funding assignment is decided the way it is actually decided -
"she goes onto the seed grant on 1 November and comes off when the award ends the
following August" - while everything downstream of it (the spreadsheets, the runway, the
fiscal-year salary blend, the admin audit) works in whole terms. This module is the one
place those are reconciled, so the app and the importer can never disagree about what a
range of dates is worth.

It is also the one place the calendar itself is defined. Term boundaries, term lengths
in person-months, and where the fiscal year starts all come from etl/calendar.json;
nothing else in the codebase may hard-code them. That file is editable, so a term whose
dates shift, or an institution whose fiscal year does not begin on 1 July, is a settings
change rather than a hunt through five modules.

The month figure for a PARTIAL term is deliberately not calendar arithmetic. A term's
length is whatever the calendar file says it is - conventionally 4.5 / 3 / 4.5 here,
which does not match the terms' real day counts of 134 / 92 / 139. Prorating by days
*within* the term keeps both facts true: a partial term is proportional to the days
actually worked, and a full term still comes to exactly the length on file.
"""
import datetime as _dt
import json as _json
import os as _os
import threading as _threading

ROOT = _os.path.dirname(_os.path.dirname(_os.path.abspath(__file__)))
CONFIG = _os.path.join(ROOT, "etl", "calendar.json")

# Used when the file is missing or unreadable. Identical to what the app has always
# assumed, so losing the file degrades to the old behaviour rather than to nonsense.
DEFAULT = {
    "terms": [
        {"name": "Spring", "start": "01-01", "end": "05-14", "months": 4.5},
        {"name": "Summer", "start": "05-15", "end": "08-14", "months": 3.0,
         "fy_split": [1.5, 1.5]},
        {"name": "Fall", "start": "08-15", "end": "12-31", "months": 4.5},
    ],
    "fiscal_year": {"start_month": 7, "start_day": 1, "named_for": "end"},
}

_LOCK = _threading.Lock()
_STATE = {"cfg": None, "mtime": None}


# ---------------------------------------------------------------- loading

def _md(s, fallback=(1, 1)):
    """'05-14' -> (5, 14)."""
    try:
        m, d = str(s).split("-")[:2]
        return int(m), int(d)
    except (ValueError, AttributeError):
        return fallback


def _normalise(raw):
    """Fill in what a hand-edited file may have left out, and sort terms by start date."""
    cfg = {"terms": [], "fiscal_year": dict(DEFAULT["fiscal_year"])}
    terms = [t for t in (raw.get("terms") or []) if t.get("name")]
    if not terms:
        terms = [dict(t) for t in DEFAULT["terms"]]
    for t in terms:
        start, end = _md(t.get("start"), (1, 1)), _md(t.get("end"), (12, 31))
        entry = {
            "name": str(t["name"]).strip(),
            "start": start, "end": end,
            "start_md": "%02d-%02d" % start, "end_md": "%02d-%02d" % end,
            "months": float(t.get("months") or 0),
        }
        if t.get("fy_split"):
            try:
                entry["fy_split"] = [float(x) for x in t["fy_split"]][:2]
            except (TypeError, ValueError):
                pass
        cfg["terms"].append(entry)
    # Chronological order inside a calendar year IS the term order everywhere else -
    # the period keys, the grid columns, the runway walk. Sorting here means the file
    # can be written in any order without any of those silently disagreeing.
    cfg["terms"].sort(key=lambda t: t["start"])

    fy = raw.get("fiscal_year") or {}
    cfg["fiscal_year"] = {
        "start_month": int(fy.get("start_month") or 7),
        "start_day": int(fy.get("start_day") or 1),
        "named_for": "start" if str(fy.get("named_for", "end")).lower() == "start" else "end",
    }
    return cfg


def load(path=None, force=False):
    """The calendar, re-read when the file changes so an edit takes effect at once."""
    p = path or CONFIG
    with _LOCK:
        try:
            mtime = _os.path.getmtime(p)
        except OSError:
            mtime = None
        if not force and _STATE["cfg"] is not None and _STATE["mtime"] == mtime:
            return _STATE["cfg"]
        raw = DEFAULT
        if mtime is not None:
            try:
                raw = _json.load(open(p))
            except (ValueError, OSError):
                raw = DEFAULT
        cfg = _normalise(raw)
        _STATE["cfg"], _STATE["mtime"] = cfg, mtime
        return cfg


def reload():
    return load(force=True)


def terms():
    return load()["terms"]


def names():
    """Term names in chronological order. Replaces the old SEMESTERS constant."""
    return tuple(t["name"] for t in terms())


def term(name):
    for t in terms():
        if t["name"] == name:
            return t
    return None


def months_of(name):
    t = term(name)
    return t["months"] if t else 0.0


def year_months():
    """Total person-months the calendar assigns to a year. Should be 12."""
    return round(sum(t["months"] for t in terms()), 6)


def index_of(name):
    ns = names()
    return ns.index(name) if name in ns else len(ns)


# ---------------------------------------------------------------- validation

def problems(cfg=None):
    """Everything wrong with a calendar, as plain sentences. Empty list = usable.

    Checked here rather than at each call site so the importer, the API and the editor
    all refuse the same things for the same reasons.
    """
    cfg = cfg or load()
    ts = cfg["terms"]
    out = []
    if not ts:
        return ["the calendar has no terms in it"]

    seen = set()
    for t in ts:
        if t["name"] in seen:
            out.append(f"two terms are both called {t['name']!r}")
        seen.add(t["name"])
        if t["end"] < t["start"]:
            out.append(f"{t['name']} ends ({t['end_md']}) before it starts ({t['start_md']}) - "
                       f"a term may not run past 31 December into the next year")
        if t["months"] <= 0:
            out.append(f"{t['name']} is {t['months']:g} person-months long; it must be more than zero")

    ordered = sorted(ts, key=lambda t: t["start"])
    if ordered[0]["start"] != (1, 1):
        out.append(f"the year starts uncovered: nothing runs from 01-01 to "
                   f"{ordered[0]['start_md']} ({ordered[0]['name']} is the first term)")
    if ordered[-1]["end"] != (12, 31):
        out.append(f"the year ends uncovered: {ordered[-1]['name']} stops at "
                   f"{ordered[-1]['end_md']}, leaving a gap to 31 December")
    for a, b in zip(ordered, ordered[1:]):
        # b must begin the day after a ends. Compared in a non-leap year so 29 February
        # cannot make a legitimate boundary look like a gap.
        a_end = _dt.date(2001, *a["end"])
        b_start = _dt.date(2001, *b["start"])
        if b_start <= a_end:
            out.append(f"{a['name']} and {b['name']} overlap: {a['name']} runs to "
                       f"{a['end_md']} but {b['name']} starts on {b['start_md']}")
        elif (b_start - a_end).days > 1:
            out.append(f"there is a gap between {a['name']} (ends {a['end_md']}) and "
                       f"{b['name']} (starts {b['start_md']}) - dates in it belong to no term")

    fy = cfg["fiscal_year"]
    try:
        _dt.date(2001, fy["start_month"], fy["start_day"])
    except ValueError:
        out.append(f"the fiscal year starts on {fy['start_month']}/{fy['start_day']}, "
                   f"which is not a date")
    return out


def warnings(cfg=None):
    """Things worth saying but not worth refusing a save over."""
    cfg = cfg or load()
    out = []
    total = round(sum(t["months"] for t in cfg["terms"]), 6)
    if abs(total - 12) > 0.001:
        out.append(f"the terms add up to {total:g} person-months, not 12 - salary costed "
                   f"per person-month will be {'over' if total > 12 else 'under'}stated "
                   f"by {abs(total - 12):g} months a year")
    for t in cfg["terms"]:
        if t["end"] < t["start"]:
            continue          # already a hard problem; a negative day count adds nothing
        d = _term_days_md(t)
        implied = round(12 * d / 365.0, 2)
        if abs(implied - t["months"]) > 0.75:
            out.append(f"{t['name']} is {t['months']:g} person-months but "
                       f"{d} days long, which implies about {implied:g}")
    return out


def _term_days_md(t):
    a = _dt.date(2001, *t["start"])
    b = _dt.date(2001, *t["end"])
    return (b - a).days + 1


def implied_months(name):
    """What the dates say a term is worth, if months were derived rather than set.

    Offered in the editor next to the figure actually in use, so adopting it is a choice
    rather than something that happens to you.
    """
    t = term(name)
    if not t:
        return None
    total = sum(_term_days_md(x) for x in terms()) or 365
    return round(12.0 * _term_days_md(t) / total, 4)


# ---------------------------------------------------------------- dates

def parse_iso(s):
    """'2026-11-01' -> date, or None. Accepts a date/datetime unchanged."""
    if s is None or s == "":
        return None
    if isinstance(s, _dt.datetime):
        return s.date()
    if isinstance(s, _dt.date):
        return s
    try:
        return _dt.date.fromisoformat(str(s)[:10])
    except ValueError:
        return None


def iso(d):
    return d.isoformat() if isinstance(d, _dt.date) else None


def term_window(cal_year, semester):
    """The first and last calendar day of one term in a given year."""
    t = term(semester) or terms()[-1]
    return _dt.date(cal_year, *t["start"]), _dt.date(cal_year, *t["end"])


def semester_of(d):
    """Which term a date falls in."""
    d = parse_iso(d)
    if not d:
        return None
    for t in terms():
        if t["start"] <= (d.month, d.day) <= t["end"]:
            return t["name"]
    return None


def term_days(cal_year, semester):
    a, b = term_window(cal_year, semester)
    return (b - a).days + 1


def months_for(cal_year, semester, start=None, end=None):
    """Person-months a date range is worth inside one term.

    Dates outside the term are clamped to it; None means the term's own edge. A range
    covering the whole term returns exactly the length on file, never an approximation.
    """
    t0, t1 = term_window(cal_year, semester)
    s = max(parse_iso(start) or t0, t0)
    e = min(parse_iso(end) or t1, t1)
    if e < s:
        return 0.0
    full = months_of(semester)
    if s == t0 and e == t1:
        return full
    days = (e - s).days + 1
    return round(full * days / term_days(cal_year, semester), 4)


# A run is capped rather than trusted: a typo in an end date should not spawn four
# hundred semesters of commitments.
MAX_TERMS = 90


def expand(start, end, max_terms=MAX_TERMS):
    """Split a date range into one slice per term it touches.

    Returns [{cal_year, semester, start_date, end_date, months, partial}], in
    chronological order. `start_date`/`end_date` are the range clipped to that term, and
    `partial` says whether the slice is short of the whole term. An open-ended range (no
    `end`) runs to the end of the term its start falls in - a run has to stop somewhere,
    and guessing further would commit money nobody asked to commit.
    """
    s = parse_iso(start)
    e = parse_iso(end)
    if not s and not e:
        return []
    if not s:
        s = e
    if not e:
        _, e = term_window(s.year, semester_of(s) or names()[-1])
    if e < s:
        return []

    out = []
    for year in range(s.year, e.year + 1):
        for t in terms():
            t0, t1 = term_window(year, t["name"])
            if t1 < s or t0 > e:
                continue
            a, b = max(s, t0), min(e, t1)
            mo = months_for(year, t["name"], a, b)
            if mo <= 0:
                continue
            out.append({
                "cal_year": year, "semester": t["name"],
                "start_date": iso(a), "end_date": iso(b),
                "months": mo,
                "partial": not (a == t0 and b == t1),
            })
            if len(out) >= max_terms:
                return out
    return out


def span_bounds(slices):
    """The outer dates of a set of slices - what the run reads as when shown back."""
    if not slices:
        return None, None
    return (min(x["start_date"] for x in slices),
            max(x["end_date"] for x in slices))


def describe(start, end):
    """One-line summary of a run, for issues and toasts."""
    sl = expand(start, end)
    if not sl:
        return "no terms"
    mo = round(sum(x["months"] for x in sl), 2)
    terms_txt = " · ".join(f"{x['semester'][:2]} {str(x['cal_year'])[2:]}" for x in sl)
    return f"{mo:g} mo across {len(sl)} term{'s' if len(sl) != 1 else ''} ({terms_txt})"


# ---------------------------------------------------------------- fiscal years

def fy_start_md():
    fy = load()["fiscal_year"]
    return fy["start_month"], fy["start_day"]


def fy_named_for_end():
    return load()["fiscal_year"]["named_for"] == "end"


def fy_of(d):
    """Fiscal year containing a date, under the configured start and naming."""
    d = parse_iso(d)
    if not d:
        return None
    started = (d.month, d.day) >= fy_start_md()
    # `started` means this date is in the fiscal year that BEGAN in its calendar year.
    return (d.year + 1 if started else d.year) if fy_named_for_end() else \
           (d.year if started else d.year - 1)


def fy_label(fy):
    return "FY" + str(int(fy))[2:]


def fy_bounds(fy):
    """First and last calendar day of a fiscal year."""
    m, dd = fy_start_md()
    begin_year = int(fy) - 1 if fy_named_for_end() else int(fy)
    a = _dt.date(begin_year, m, dd)
    return a, _dt.date(begin_year + 1, m, dd) - _dt.timedelta(days=1)


def current_fiscal_year(today=None):
    return fy_of(today or _dt.date.today())


def fy_cut_in(cal_year):
    """The fiscal-year boundary date that can fall inside `cal_year`, or None."""
    m, dd = fy_start_md()
    if (m, dd) == (1, 1):
        return None                      # the fiscal year is the calendar year
    try:
        return _dt.date(cal_year, m, dd)
    except ValueError:
        return None


def fy_months(cal_year, semester, start=None, end=None):
    """A slice's months broken down by fiscal year: [(fy, months), ...].

    A term that straddles the fiscal-year boundary is divided there. A PARTIAL one is
    divided on its real dates - someone who joins after the boundary is wholly in the
    later fiscal year - while a WHOLE one may carry an explicit `fy_split` in the
    calendar file. Summer does: the lab has always costed it as an even 1.5 / 1.5 rather
    than the 1.5326 / 1.4674 its days imply, and that convention is what every figure on
    file was computed with.
    """
    t0, t1 = term_window(cal_year, semester)
    s = max(parse_iso(start) or t0, t0)
    e = min(parse_iso(end) or t1, t1)
    if e < s:
        return []
    cut = fy_cut_in(cal_year)
    whole = (s == t0 and e == t1)

    if cut is None or e < cut or s >= cut:      # never crosses the boundary
        return [(fy_of(s), months_for(cal_year, semester, s, e))]

    if whole:
        t = term(semester) or {}
        split = t.get("fy_split")
        if split and len(split) == 2:
            return [(fy_of(s), float(split[0])), (fy_of(cut), float(split[1]))]
    before = months_for(cal_year, semester, s, cut - _dt.timedelta(days=1))
    after = months_for(cal_year, semester, cut, e)
    return [(fy_of(s), before), (fy_of(cut), after)]


def fy_chunks(cal_year, semester, start=None, end=None):
    """Like fy_months, but each chunk also carries the DATES it covers.

    The months stay as fy_months computes them - a whole term still honours whatever
    convention the calendar sets for it - while the dates say which part of the calendar
    each chunk actually spans. That is what lets a rate that changed partway through a
    fiscal year be applied to the right days without disturbing the month figures.

    Returns [(fiscal_year, months, first_day, last_day), ...].
    """
    t0, t1 = term_window(cal_year, semester)
    s = max(parse_iso(start) or t0, t0)
    e = min(parse_iso(end) or t1, t1)
    if e < s:
        return []
    parts = fy_months(cal_year, semester, s, e)
    if len(parts) == 1:
        return [(parts[0][0], parts[0][1], s, e)]
    cut = fy_cut_in(cal_year)
    return [(parts[0][0], parts[0][1], s, cut - _dt.timedelta(days=1)),
            (parts[1][0], parts[1][1], cut, e)]


def fy_split(cal_year, semester):
    """A whole term's months by fiscal year. The common case of fy_months()."""
    return fy_months(cal_year, semester)


def pkey_of(x, semester=None):
    """The app's period key for a slice: year * 10 + term index.

    Accepts either a slice dict from expand() or a (cal_year, semester) pair, so callers
    can key on a period without re-deriving the ordering the grid already uses.
    """
    if semester is None:
        x, semester = x["cal_year"], x["semester"]
    return x * 10 + index_of(semester)


def sql_order(col="semester"):
    """SQL that sorts terms chronologically, built from the calendar rather than assumed.

    Every query that walks periods in order needs this, and hard-coding it meant the
    order was asserted in ten different places. Term names come from the config file, so
    they are quoted defensively even though they never reach here from a request.
    """
    parts = []
    for i, n in enumerate(names()):
        safe = str(n).replace("'", "''")
        parts.append(f"WHEN '{safe}' THEN {i}")
    return f"CASE {col} " + " ".join(parts) + f" ELSE {len(names())} END"


def as_dict():
    """The whole calendar, shaped for the API and the editor."""
    cfg = load()
    return {
        "terms": [{
            "name": t["name"], "start": t["start_md"], "end": t["end_md"],
            "months": t["months"],
            "fy_split": t.get("fy_split"),
            "days": _term_days_md(t),
            "implied_months": implied_months(t["name"]),
        } for t in cfg["terms"]],
        "fiscal_year": dict(cfg["fiscal_year"]),
        "year_months": year_months(),
        "problems": problems(cfg),
        "warnings": warnings(cfg),
    }


def term_fiscal_year(cal_year, semester):
    """The fiscal year a whole term mostly belongs to.

    A term split across two returns the later one; use fy_months when the division
    actually matters.
    """
    parts = fy_months(cal_year, semester)
    return parts[-1][0] if parts else None


def sql_term_fy(year_col="cal_year", sem_col="semester"):
    """SQL mapping a (year, term) pair to its fiscal year.

    Generated from the calendar rather than written out, so moving the fiscal-year start
    moves every query that groups by it instead of leaving some behind.
    """
    parts = []
    for n in names():
        safe = str(n).replace("'", "''")
        # offset is the same for every calendar year, so probe one and reuse it
        off = term_fiscal_year(2000, n) - 2000
        parts.append(f"WHEN '{safe}' THEN {year_col} + {off}")
    return f"CASE {sem_col} " + " ".join(parts) + f" ELSE {year_col} END"


def sql_term_date(which, year_col="cal_year", sem_col="semester"):
    """SQL giving a term's first or last calendar day as an ISO string.

    `which` is 'start' or 'end'. Used where a query has to ask whether a term had begun
    or ended by some date - which is a calendar question, not a fact to hard-code.
    """
    key = "start_md" if which == "start" else "end_md"
    parts = []
    for t in terms():
        safe = str(t["name"]).replace("'", "''")
        parts.append(f"WHEN '{safe}' THEN '-{t[key]}'")
    tail = terms()[-1][key] if terms() else "12-31"
    return (f"({year_col} || CASE {sem_col} " + " ".join(parts)
            + f" ELSE '-{tail}' END)")
