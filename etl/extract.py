#!/usr/bin/env python3
"""
Extract the lab's Google Sheets workbooks into the local grants.db.

Usage:  python3 etl/extract.py [--grants X.xlsx] [--orders Y.xlsx] [--db path]

Idempotent: rebuilds the database from scratch every run, so re-export the
sheets and re-run whenever you want a fresh snapshot.
"""
import argparse, datetime as dt, json, os, re, sqlite3, sys, warnings
warnings.filterwarnings("ignore")
import openpyxl

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "etl"))
import spans as SPAN
import settings as SETTINGS
# The calendar is defined once, in etl/calendar.json, and read through etl/spans.py.
# These names are kept because the rest of this file reads better with them, but they are
# now views onto that config rather than facts asserted here - editing the calendar moves
# them, and nothing in this module needs to know.
def SEMESTERS():
    return SPAN.names()


def SEM_BOUNDS():
    return {t["name"]: (t["start"], t["end"]) for t in SPAN.terms()}


def SEM_MONTHS():
    return {t["name"]: t["months"] for t in SPAN.terms()}


# Categories that appear as column headers on the per-grant tabs.
CATEGORY_KIND = {
    "Salaries & Fringe": "personnel",
    "Travel": "travel",
    "Consumables": "supplies",
    "Chemicals & Reagents": "supplies",
    "Enzymes": "supplies",
    "DNA Synthesis": "supplies",
    "Core Facilities & External Services": "services",
    "Computers & Accessories": "equipment",
    "Software": "other",
    "Computing Resources": "other",
    "Labware": "supplies",
    "Equipment": "equipment",
    "Publication Expenses": "other",
    "Indirects": "other",
    "Sequencing": "services",
    "Other": "other",
}

# The university's expenditure types, mapped onto the categories the lab budgets in.
# Their chart of accounts is not the lab's, and the mapping is a judgement call - override
# any line of it in etl/audit.json rather than editing here.
ADMIN_CATEGORY_MAP = {
    "EQP: Equipment Over 5K":                       "Equipment",
    "ODC: Equipment Under 5K":                      "Equipment",
    "ODC: Supplies Laboratory":                     "Consumables",
    "ODC: Supplies Research":                       "Consumables",
    "ODC: Supplies - Lab and Research Supplies":    "Consumables",
    "ODC: Supplies Chemicals":                      "Chemicals & Reagents",
    "ODC: Chemistry Storeroom":                     "Chemicals & Reagents",
    "ODC: Supplies Office":                         "Other",
    "ODC: Supplies - Office and Educational Supplies": "Other",
    "ODC: Freight and Shipping Expenses":           "Other",
    "ODC: Copies/Printing/Computer Usage":          "Other",
    "ODC: Computer and Peripherals Under $5000":    "Computers & Accessories",
    "ODC: Computer Online Services":                "Software",
    "ODC: Computer Usage Costs":                    "Computing Resources",
    "ODC: Internal Charge - Research Services: Instrumentation User Fee":
                                                    "Core Facilities & External Services",
    "ODC: Internal Charge - Research Services: Professional Services \u2013 General":
                                                    "Core Facilities & External Services",
    "ODC: Professional Service Agreement":          "Core Facilities & External Services",
    "ODC: Conference and Training":                 "Travel",
    "TRV: Travel Expenses - Airfare":               "Travel",
    "TRV: Travel Expenses - Lodging":               "Travel",
    "TRV: Travel Expenses - Meals":                 "Travel",
    "TRV: Travel Expenses - Other":                 "Travel",
    "TRV: Travel Expenses - International Lodging": "Travel",
    "TRV: Travel Expenses - International Other":   "Travel",
    "S&W: Graduate Research Assts":                 "Salaries & Fringe",
    "S&W: Deans/Staff Rate":                        "Salaries & Fringe",
}

# Which per-grant tabs the grants workbook has, and what each one is called. This is your
# lab's spreadsheet layout, not a fact about the app, so it lives in etl/grants.json under
# "grant_tabs" - an empty mapping simply means no per-grant tabs to read.
def grant_tabs(cfg=None):
    cfg = cfg if cfg is not None else _grants_cfg()
    out = {}
    for tab, spec in (cfg.get("grant_tabs") or {}).items():
        if isinstance(spec, dict):
            out[tab] = (spec.get("name") or tab, spec.get("status") or "active")
        elif isinstance(spec, (list, tuple)) and len(spec) >= 2:
            out[tab] = (spec[0], spec[1])
        else:
            out[tab] = (str(spec), "active")
    return out


def _grants_cfg():
    path = os.path.join(ROOT, "etl", "grants.json")
    try:
        return json.load(open(path))
    except (OSError, ValueError):
        return {}


# ---------------------------------------------------------------- helpers
def fy_split(cal_year, semester):
    """How a semester's months divide across fiscal years (FY runs 1 Jul - 30 Jun,
    named for the year it ends).

        Spring 2027  1 Jan - 14 May 2027    -> 4.5 months, all FY2027
        Summer 2027  15 May - 14 Aug 2027   -> 1.5 months FY2027 (15 May - 30 Jun)
                                            + 1.5 months FY2028 (1 Jul - 14 Aug)
        Fall   2026  15 Aug - 31 Dec 2026   -> 4.5 months, all FY2027

    A fiscal year therefore holds Summer(second half) + Fall + Spring + Summer(first half)
    = 1.5 + 4.5 + 4.5 + 1.5 = 12 months.

    Returns [(fiscal_year, months), ...].
    """
    return SPAN.fy_months(cal_year, semester)


def fiscal_year(cal_year, semester):
    """The fiscal year a semester mostly belongs to. A term split evenly across two
    returns the later one - use fy_split when the division actually matters."""
    parts = SPAN.fy_months(cal_year, semester)
    return parts[-1][0] if parts else None


def fiscal_years_of(cal_year, semester):
    return [fy for fy, _ in fy_split(cal_year, semester)]


def current_fiscal_year(today=None):
    """The fiscal year we are in now. Salary is entered up to here; later years are
    projected forward at the latest known rate."""
    return SPAN.current_fiscal_year(today)


def fy_of_date(iso):
    """Fiscal year containing an ISO date, under the configured fiscal-year start."""
    if not iso or len(iso) < 7:
        return None
    return SPAN.fy_of(iso)


def fy_label(fy):
    return f"FY{str(fy)[2:]}"


def covers_of(pm_salary, pm_supplies, dollars):
    """What a fund covers for a person, inferred from which person-month figures are set."""
    sal = bool(pm_salary) or bool(dollars)
    sup = bool(pm_supplies)
    return "both" if (sal and sup) else ("supplies" if sup else "salary")


def num(v):
    if v is None or v == "":
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).replace("$", "").replace(",", "").strip()
    if s.startswith("(") and s.endswith(")"):
        s = "-" + s[1:-1]
    try:
        return float(s)
    except ValueError:
        return 0.0

def txt(v):
    if v is None:
        return None
    s = str(v).strip()
    return s or None

def as_date(v):
    """Return ISO date string, or (None, reason) style flag via second value."""
    if v is None or str(v).strip() == "":
        return None, None
    if isinstance(v, (dt.datetime, dt.date)):
        return v.strftime("%Y-%m-%d"), None
    s = str(v).strip()
    if s.startswith("#"):                       # #VALUE! etc
        return None, ("error", f"date cell contains spreadsheet error {s!r}")
    for fmt in ("%Y-%m-%d", "%m/%d/%Y", "%m/%d/%y", "%Y-%m-%d %H:%M:%S"):
        try:
            return dt.datetime.strptime(s.split(".")[0], fmt).strftime("%Y-%m-%d"), None
        except ValueError:
            pass
    return None, ("error", f"unparseable date {s!r}")

def semester_of(iso):
    """Which term a date falls in, per etl/calendar.json."""
    return SPAN.semester_of(iso) if iso else None

def clean_year(v, iso=None):
    """-> (year, problem) where problem is None, or (severity, message)."""
    blank = v is None or str(v).strip() == ""
    y = 0 if blank else int(num(v))
    if 2000 <= y <= 2100:
        return y, None
    if iso:
        sev = "info" if blank else "error"
        why = "blank" if blank else f"{v!r} out of range"
        return int(iso[:4]), (sev, f"year {why}; backfilled {iso[:4]} from order date")
    sev = "warning" if blank else "error"
    return None, (sev, f"year {'blank' if blank else repr(v) + ' out of range'} and no date to fall back on")


# The columns the New Orders tab is read with. The first two are the only ones the
# importer insists on - a row is recognised by having an order number or an item, and
# priced from the total. Everything else is optional and simply enriches what is known.
ORDER_COLUMNS = [
    ("Order #", 9, "Sequential. The importer uses it to recognise a row."),
    ("Date Ordered", 13, "YYYY-MM-DD. Sets the term and the year if those are blank."),
    ("Item", 38, "What was bought."),
    ("Vendor", 18, "Who it was bought from."),
    ("Catalog #", 14, "Optional."),
    ("Quantity", 9, "Optional; checked against the total."),
    ("Price/item", 11, "Optional; checked against the total."),
    ("Shipping/Fees", 13, "Optional; added to quantity x price when checking."),
    ("Total Price", 12, "REQUIRED. What the order actually cost."),
    ("Category", 26, "One of the lab's budget categories - see the list on this sheet."),
    ("Project Number", 16, "The grant it is charged to. Must match a grant the app knows."),
    ("Requestor", 16, "Who asked for it. Matched to a person by name or netID."),
    ("PO#", 12, "Optional."),
    ("Date Received", 13, "Optional."),
    ("Year", 7, "Optional; derived from Date Ordered when blank."),
    ("Semester", 10, "Optional; derived from Date Ordered when blank."),
    ("Link", 30, "Optional."),
]


def make_starter_orders(path, overwrite=False):
    """Write an empty orders workbook with the New Orders tab the importer expects.

    A lab starting from nothing has no spreadsheet to import, and guessing the column
    names from an error message is a poor first experience. This produces the real thing,
    empty: upload it to Google Sheets and start typing, or fill it in locally.

    Returns (path, note). Never overwrites an existing file unless asked - a snapshot is
    somebody's data and this is not the code that gets to decide it is disposable.
    """
    if os.path.exists(path) and not overwrite:
        return None, f"{os.path.basename(path)} already exists - not overwriting it"
    try:
        from openpyxl.styles import Font, PatternFill, Alignment
        from openpyxl.utils import get_column_letter
        from openpyxl.worksheet.datavalidation import DataValidation
    except ImportError:
        return None, "openpyxl is needed to write a workbook"

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "New Orders"
    head = Font(bold=True, color="FFFFFF")
    fill = PatternFill("solid", fgColor="333333")
    for i, (name, width, _) in enumerate(ORDER_COLUMNS, 1):
        c = ws.cell(1, i, name)
        c.font, c.fill = head, fill
        c.alignment = Alignment(vertical="center")
        ws.column_dimensions[get_column_letter(i)].width = width
    ws.freeze_panes = "A2"

    # Dropdowns on the two columns whose values have to match something the app knows.
    # A typo in either is the most common reason a row imports oddly.
    def col(name):
        return get_column_letter([c[0] for c in ORDER_COLUMNS].index(name) + 1)

    cats = DataValidation(type="list", allow_blank=True,
                          formula1='"' + ",".join(CATEGORY_KIND) + '"')
    ws.add_data_validation(cats)
    cats.add(f"{col('Category')}2:{col('Category')}5000")
    sems = DataValidation(type="list", allow_blank=True,
                          formula1='"' + ",".join(SEMESTERS()) + '"')
    ws.add_data_validation(sems)
    sems.add(f"{col('Semester')}2:{col('Semester')}5000")

    # What each column is for, kept beside the sheet rather than in a README nobody opens.
    about = wb.create_sheet("About this sheet")
    about.column_dimensions["A"].width = 20
    about.column_dimensions["B"].width = 86
    rows = [("New Orders", "The tab the app reads. Do not rename it."),
            ("", ""),
            ("Column", "What it is")]
    rows += [(n, d) for n, _, d in ORDER_COLUMNS]
    rows += [("", ""),
             ("Categories", ", ".join(CATEGORY_KIND)),
             ("Terms", ", ".join(SEMESTERS())),
             ("", ""),
             ("Adding rows", "Add them under the header. Blank rows are skipped."),
             ("Other tabs", "You may add your own; the app only reads the ones it knows."),
             ("Sharing", "To let the app pull this automatically, share it as "
                         "'anyone with the link can view' and set the link under Sheets... "
                         "in the app. Anything else must be exported by hand into data/raw/.")]
    for r, (a, b) in enumerate(rows, 1):
        about.cell(r, 1, a).font = Font(bold=True)
        about.cell(r, 2, b)

    os.makedirs(os.path.dirname(path), exist_ok=True)
    wb.save(path)
    return path, (f"wrote {os.path.basename(path)} with an empty New Orders tab "
                  f"({len(ORDER_COLUMNS)} columns)")


# A blanket PO has two sides in the order log, told apart by category: lines in
# PO_CATEGORY put money ON the PO, every other line carrying the number draws it down.
# serve.py:api_pos splits it the same way; the two must agree or the app and the issue
# list would disagree about the same PO.
PO_CATEGORY = "Purchase Order"
PO_LEDGER = "('canonical')"          # what counts as spend, and as a draw on a PO
PO_ROLE_ENC = "encumbrance"          # a line that puts money ON a PO; never spend

# source name in `All Orders` -> (its own tab, name column, price column). The tabs are
# NOT imported - every line on them is already in the consolidated log. This is only so
# check_all_orders can compare the two and notice when the consolidation has gone stale.
VENDOR_TABS = {
    "Plasmidsaurus": ("Plasmidsaurus Orders", "Name", "Price"),
    "Twist": ("Twist Orders", "Item", "Price"),
    "IDT": ("IDT Orders", "Item(s)", "Price"),
    "Genewiz": ("GenewizAzenta Orders", "Order Name", "Price"),
    "Quintara": ("Quintara Orders", "Order Name", "Price"),
    "Addgene": ("Addgene Orders", "Item", "Price"),
}


class Loader:
    def __init__(self, db_path):
        if os.path.exists(db_path):
            os.remove(db_path)
        self.cx = sqlite3.connect(db_path)
        self.cx.executescript(open(os.path.join(ROOT, "db", "schema.sql")).read())
        # Record which schema this copy was built from. serve.py checks it at launch, so a
        # schema change that arrives by `git pull` is rebuilt for rather than surfacing as
        # a tab that will not draw. See `db_build` in db/schema.sql.
        self.cx.execute("INSERT OR REPLACE INTO db_build (id,schema_hash,built_at) "
                        "VALUES(1,?,?)",
                        (SETTINGS.schema_hash(),
                         dt.datetime.now().isoformat(timespec="seconds")))
        self.cx.commit()
        self.alias = {}       # lowercase alias -> person_id
        self.grant_by_code = {}
        self.cats = set()

    # ---- infra
    def issue(self, severity, area, locator, detail, key=None):
        # Only whitelisted areas are recorded. Everything else is still computed - the
        # checks run either way - it just does not clutter the tab.
        if getattr(self, "report_areas", None) is not None and area not in self.report_areas:
            return
        self.cx.execute("INSERT INTO issues(severity,area,locator,detail,key) VALUES(?,?,?,?,?)",
                        (severity, area, locator, detail, key))

    def category(self, name):
        name = (name or "Other").strip()
        key = name.lower()
        canon = {"labware": "Labware", "sequencing": "Sequencing"}.get(key, name)
        if canon not in self.cats:
            self.cx.execute("INSERT OR IGNORE INTO categories(name,kind,sort_order) VALUES(?,?,?)",
                            (canon, CATEGORY_KIND.get(canon, "other"), len(self.cats)))
            self.cats.add(canon)
        return canon

    def person(self, raw):
        """Resolve a free-text person reference to a person_id, creating unknowns."""
        s = txt(raw)
        if not s:
            return None, None
        # strip trailing notes: "MT- Continuous Evolution insert linerization"
        head = re.split(r"\s*[-–:]\s|\s{2,}", s)[0].strip()
        for cand in (s, head):
            pid = self.alias.get(cand.lower())
            if pid:
                return pid, s
        if s.lower() in self.ignore:
            return None, s
        if s.lower() in getattr(self, "not_people", set()):
            self.issue("info", "people", "-",
                       f"{s!r} appears in a Lab Member column but is listed as not-a-person; left unattributed")
            return None, s
        # unrecognised -> create a placeholder so nothing is silently dropped
        label = f"Unresolved: {head[:40]}"
        row = self.cx.execute("SELECT id FROM people WHERE display_name=?", (label,)).fetchone()
        if row:
            pid = row[0]
        else:
            pid = self.cx.execute(
                "INSERT INTO people(display_name,role,status,notes) VALUES(?,?,?,?)",
                (label, None, "unknown", "auto-created by ETL; map it in etl/people.json")
            ).lastrowid
            self.issue("warning", "people", "-", f"unrecognised person reference {s!r} -> placeholder created")
        self.alias[head.lower()] = pid
        return pid, s

    def canon_code(self, code):
        """A project number as it should be filed, after any rename.

        A grant's code comes off cell B1 of its tab, so renaming one in the app cannot
        change the spreadsheet - the sheet would put the old number straight back on the
        next import. `code_overrides` in etl/grants.json is what makes the rename stick,
        and applying it HERE means it holds for every route a code arrives by: the grant
        tabs, the Main registry, and the Project Number on an order line.
        """
        c = txt(code)
        if not c:
            return c
        if not hasattr(self, "_code_overrides"):
            self._code_overrides = {}
            try:
                cfg = json.load(open(os.path.join(ROOT, "etl", "grants.json")))
                self._code_overrides = {k: v for k, v in
                                        (cfg.get("code_overrides") or {}).items()
                                        if not k.startswith("_") and v}
            except (OSError, ValueError):
                pass
        return self._code_overrides.get(c, c)

    def grant(self, code, create_if_missing=True):
        c = self.canon_code(code)
        if not c or c.upper() in ("N/A", "NA", "CANCELLED"):
            return None
        if c in self.grant_by_code:
            return self.grant_by_code[c]
        if not create_if_missing:
            return None
        gid = self.cx.execute(
            "INSERT INTO grants(code,name,status,source_sheet,notes) VALUES(?,?,?,?,?)",
            (c, c, "unknown", "inferred", "seen only as a Project Number in a line item; no dedicated tab")
        ).lastrowid
        self.grant_by_code[c] = gid
        self.issue("warning", "grants", "-",
                   f"project number {c!r} used in line items but has no grant tab")
        return gid

    # ---- loaders
    def load_issue_config(self, path):
        self.report_areas = None
        if not os.path.exists(path):
            return
        cfg = json.load(open(path))
        areas = cfg.get("report_areas")
        self.report_areas = set(areas) if areas is not None else None

    def check_order_lines(self):
        """Problems with individual order lines - the things that actually need a decision."""
        rate_restrict = {r[0]: r[1] for r in self.cx.execute(
            "SELECT category, restricted_to FROM supply_rates WHERE restricted_to IS NOT NULL")}
        for r in self.cx.execute("""
                SELECT t.id, t.source, t.source_row, t.order_no, t.item, t.total, t.category,
                       t.date_ordered, t.quantity, t.unit_price, t.fees, t.grant_id,
                       g.code, g.name, g.start_date, g.end_date
                FROM transactions t LEFT JOIN grants g ON g.id=t.grant_id
                WHERE t.ledger_role='canonical'"""):
            (tid, src, row, ono, item, total, cat, dt, qty, price, fees,
             gid, code, gname, gs, ge) = r
            where = f"{src}!row{row}" if row else src
            label = f"#{ono} " if ono else ""
            name = str(item)[:46] if item else "(no description)"
            # Key on the order number where there is one, so inserting a row in the sheet
            # does not resurface every problem below it. Fall back to the row number.
            ident = f"po{ono}" if ono else f"r{row}"
            stem = f"{src}:{ident}:{str(item or '')[:24].strip().lower()}"
            k = lambda kind: f"{stem}:{kind}"

            if gid is None:
                self.issue("error", "orders", where,
                           f"{label}{name} — ${total or 0:,.2f} is not assigned to a grant",
                           k("no-grant"))
            else:
                if cat in rate_restrict and rate_restrict[cat] != code:
                    self.issue("error", "orders", where,
                               f"{label}{name} — {cat} is charged to {code} but is restricted to "
                               f"{rate_restrict[cat]}", k("restricted"))
                if dt and gs and dt < gs:
                    self.issue("error", "orders", where,
                               f"{label}{name} — dated {dt}, before {gname}'s award starts ({gs})",
                               k("before-award"))
                if dt and ge and dt > ge:
                    self.issue("error", "orders", where,
                               f"{label}{name} — dated {dt}, after {gname}'s award ended ({ge})",
                               k("after-award"))
            if not dt:
                self.issue("warning", "orders", where,
                           f"{label}{name} — ${total or 0:,.2f} has no order date, so it cannot be "
                           f"placed in a term", k("no-date"))
            if qty and price:
                exp = qty * price + (fees or 0)
                if abs(exp - (total or 0)) > 0.02:
                    self.issue("warning", "orders", where,
                               f"{label}{name} — total ${total or 0:,.2f} does not match "
                               f"{qty:g} x ${price:,.2f}" + (f" + ${fees:,.2f}" if fees else "")
                               + f" = ${exp:,.2f}", k("total-mismatch"))

    def load_people(self, cfg_path):
        # A fresh clone has no settings files at all. Everything here has a sensible empty
        # default, so a missing file means "nothing configured yet" rather than a crash -
        # the app has to be able to start before it has been given anything.
        cfg = json.load(open(cfg_path)) if os.path.exists(cfg_path) else {}
        self.ignore = {a.lower() for a in cfg.get("ignore_aliases", [])}
        # values that look like a person but are not one (product codes in a "Lab Member" column)
        self.not_people = {a.lower() for a in cfg.get("not_people", {}).get("aliases", [])}
        # salary blocks the user deleted in the app: skip them entirely
        self.ignore_blocks = {int(r) for r in cfg.get("ignore_salary_blocks", [])}
        self.block_owner = {}   # Salaries & Fringe header row -> person_id
        for p in cfg.get("people") or []:
            status = p.get("status") or ("active" if p.get("confident") else "unconfirmed")
            pid = self.cx.execute(
                "INSERT INTO people(display_name,netid,role,status,notes,start_date,end_date) "
                "VALUES(?,?,?,?,?,?,?)",
                (p["display_name"], p.get("netid"), p.get("role"), status, p.get("notes"),
                 p.get("start_date"), p.get("end_date"))
            ).lastrowid
            for a in p["aliases"]:
                self.alias[a.lower()] = pid
                self.cx.execute("INSERT OR REPLACE INTO person_aliases(alias,person_id,confident) VALUES(?,?,?)",
                                (a, pid, 1 if p.get("confident") else 0))
            if p.get("salary_block_row"):
                self.block_owner[int(p["salary_block_row"])] = pid
            if not p.get("confident"):
                self.issue("info", "people", "etl/people.json",
                           f"identity of {p['display_name']!r} is a guess - confirm")
        for alias, owner in cfg.get("shared_order_aliases", {}).items():
            if alias.startswith("_"):
                continue
            pid = self.cx.execute("SELECT id FROM people WHERE display_name=?", (owner,)).fetchone()
            if pid:
                self.alias[alias.lower()] = pid[0]
                self.cx.execute("INSERT OR REPLACE INTO person_aliases(alias,person_id,confident) VALUES(?,?,0)",
                                (alias, pid[0]))
                self.issue("info", "people", "etl/people.json",
                           f"shared order {alias!r} attributed to {owner!r} (the first name listed)")

    def load_grant_budgets(self, path):
        """Per-year salary and supply budgets the user set themselves."""
        if not os.path.exists(path):
            return
        cfg = json.load(open(path))
        n = 0
        for code, years in (cfg.get("budgets") or {}).items():
            if code.startswith("_"):
                continue
            if not self.grant_by_code.get(code):
                self.issue("warning", "config", "etl/grant_budgets.json",
                           f"budget set for {code!r}, which is not a tracked grant")
                continue
            for fy, vals in (years or {}).items():
                if str(fy).startswith("_"):
                    continue
                v = vals if isinstance(vals, dict) else {"salary": vals}
                self.cx.execute("INSERT OR REPLACE INTO grant_budgets"
                                "(grant_code,fiscal_year,salary,supplies,travel,note)"
                                " VALUES(?,?,?,?,?,?)",
                                (code, int(fy), float(v.get("salary") or 0),
                                 float(v.get("supplies") or 0), float(v.get("travel") or 0),
                                 v.get("note")))
                n += 1
        self.cx.commit()
        if n:
            self.issue("info", "budgets", "etl/grant_budgets.json",
                       f"loaded {n} per-year budget line(s)")

    def load_supply_rates(self, path):
        """Per-person-month supply rates that turn assigned supply months into an
        expected spend. These are what the spreadsheet's budget columns were built from."""
        if not os.path.exists(path):
            return
        cfg = json.load(open(path))
        pm = cfg.get("per_person_month", {}) or {}
        flat = cfg.get("per_year_flat", {}) or {}
        separate = {c for c in (cfg.get("budgeted_separately") or []) if not c.startswith("_")}
        for c in separate:
            pm.pop(c, None)
            self.issue("info", "supply rates", c,
                       "budgeted separately per grant, so it is not projected from person-months")
        restricted = {k: v for k, v in (cfg.get("restricted_to") or {}).items()
                      if not k.startswith("_")}
        lab_wide = {c for c in (cfg.get("lab_wide") or []) if not c.startswith("_")}
        for cat in set(pm) | set(flat) | set(restricted) | lab_wide:
            if cat.startswith("_"):
                continue
            self.cx.execute("INSERT OR REPLACE INTO supply_rates"
                            "(category,per_person_month,per_year_flat,restricted_to,scope)"
                            " VALUES(?,?,?,?,?)",
                            (self.category(cat), float(pm.get(cat) or 0),
                             float(flat.get(cat) or 0), restricted.get(cat),
                             "lab" if cat in lab_wide else "grant"))
        for cat in sorted(lab_wide):
            self.issue("info", "supply rates", cat,
                       "projected against the whole lab's supply months, not just the grant's own")
        for cat, code in restricted.items():
            if not self.grant_by_code.get(code):
                self.issue("warning", "supply rates", cat,
                           f"restricted to grant {code!r}, which is not a tracked grant")
                continue
            self.issue("info", "supply rates", cat,
                       f"only {code} may carry this category; it is projected for that grant alone")
            for r in self.cx.execute("""
                    SELECT COALESCE(g.code,'(unattributed)') code, COUNT(*) n, ROUND(SUM(t.total),2) amt
                    FROM transactions t LEFT JOIN grants g ON g.id=t.grant_id
                    WHERE t.category=? AND t.ledger_role='canonical'
                      AND (g.code IS NULL OR g.code <> ?)
                    GROUP BY g.code ORDER BY amt DESC""", (cat, code)):
                self.issue("error", "supply rates", f"{cat} / {r[0]}",
                           f"{r[1]} line(s) totalling ${r[2]:,.2f} charge {cat!r} to {r[0]}, but it is "
                           f"restricted to {code}. Move them, or lift the restriction.")
        self.cx.commit()
        total = sum(float(v or 0) for k, v in pm.items() if not k.startswith("_"))
        if total:
            self.issue("info", "supply rates", "etl/supply_rates.json",
                       f"expected supplies run at ${total:,.2f} per person-month across "
                       f"{len([k for k in pm if not k.startswith('_')])} categories")
        for cat in (cfg.get("_unmodelled") or []):
            self.issue("info", "supply rates", cat,
                       "no expected-spend rate: this category is not projected forward")

    def load_person_month_sources(self, path):
        """Salary support awarded in person-months rather than dollars.

        These are grants like any other as far as the app is concerned - same table, same
        picker, same editor. What sets them apart is only `unit`: they hold time, not
        money, so they draw down in months and can never be charged for an order.

        Loaded FIRST, before any spreadsheet tab, so that every later reference to 'T32'
        or 'Teaching' resolves to a real grant_id instead of being stranded in
        grant_code_raw the way it was when these lived in their own table.
        """
        if not os.path.exists(path):
            return
        cfg = json.load(open(path))
        self.pool_codes = set()
        for p in cfg.get("pools", []):
            code = txt(p.get("code"))
            if not code:
                continue
            if code in getattr(self, "ignore_grants", set()):
                continue
            months = p.get("total_person_months")
            # Fringe defaults ON: it is the usual case, and a source that quietly did not
            # carry it would understate what everything else has to make up.
            fringe = 1 if p.get("covers_fringe", True) else 0
            gid = self.cx.execute(
                """INSERT INTO grants(code,name,status,unit,total_person_months,
                                      covers_fringe,kind,source_sheet,notes)
                   VALUES(?,?,?,'person_months',?,?,?,?,?)""",
                (code, p.get("name") or code, p.get("status") or "active",
                 None if months is None else float(months),
                 fringe, p.get("kind"), "funding_sources.json", p.get("notes"))).lastrowid
            self.grant_by_code[code] = gid
            self.pool_codes.add(code)
        self.cx.commit()

    def load_blanket_pos(self, path):
        """Blanket purchase orders - a ceiling agreed with one vendor, drawn down over time.

        Only the arrangement is stored. What has been authorised comes from the order log
        (one line per top-up, carrying the PO number) and what has been billed is
        estimated from the statements, so neither is duplicated here - see the notes on
        `blanket_pos` in db/schema.sql. The exception is `increases`: money added to a PO
        that never reached the order log, which nothing else can know about.
        """
        if not os.path.exists(path):
            return
        try:
            cfg = json.load(open(path))
        except ValueError:
            self.issue("error", "purchase orders", os.path.basename(path),
                       "could not be read as JSON; blanket POs were skipped")
            return
        n = 0
        for po in (cfg.get("pos") or []):
            num = txt(po.get("po_number"))
            if not num:
                continue
            code = txt(po.get("grant_code")) or None
            if code and code not in self.grant_by_code:
                self.issue("warning", "purchase orders", num,
                           f"draws on {code!r}, which is not a funding source the app knows")
            self.cx.execute(
                """INSERT OR REPLACE INTO blanket_pos
                   (po_number,vendor,grant_code,opened,expires,limit_override,
                    charged_override,status,category,notes,source)
                   VALUES(?,?,?,?,?,?,?,?,?,?,?)""",
                (num, txt(po.get("vendor")), code,
                 po.get("opened") or None, po.get("expires") or None,
                 float(po["limit"]) if po.get("limit") not in (None, "") else None,
                 float(po["charged"]) if po.get("charged") not in (None, "") else None,
                 "closed" if po.get("status") == "closed" else "open",
                 self.category(txt(po.get("category"))) if txt(po.get("category")) else None,
                 po.get("notes"), po.get("source") or "app"))
            self.load_po_increases(num, po.get("increases"))
            n += 1
        self.cx.commit()
        if n:
            self.issue("info", "purchase orders", "etl/blanket_pos.json",
                       f"{n} blanket purchase order(s) on file")

    def load_po_increases(self, num, increases):
        """Money added to a PO that never reached the order log. Added to its ceiling.

        An increase is part of the PO it belongs to, not a PO in its own right, so it is
        not counted towards what the file reports having loaded.
        """
        used, pending = set(), []
        for inc in (increases or []):
            try:
                amt = float(inc.get("amount"))
            except (TypeError, ValueError):
                self.issue("warning", "purchase orders", num,
                           f"an entry under `increases` has no readable amount "
                           f"({inc.get('amount')!r}); it was skipped")
                continue
            # The app writes `seq`; a hand-edited file may not. Honour the ones on file so
            # they keep pointing at the same entry, and number the rest around them.
            try:
                seq = int(inc["seq"])
            except (KeyError, TypeError, ValueError):
                seq = None
            if seq is None or seq in used:
                seq = None
            else:
                used.add(seq)
            pending.append((seq, inc, amt))
        nxt = 1
        for seq, inc, amt in pending:
            if seq is None:
                while nxt in used:
                    nxt += 1
                seq = nxt
                used.add(seq)
            self.cx.execute(
                "INSERT OR REPLACE INTO po_increases (po_number,seq,dated,amount,note) "
                "VALUES(?,?,?,?,?)",
                (num, seq, txt(inc.get("dated")) or None,
                 amt, txt(inc.get("note")) or None))

    def check_blanket_pos(self):
        """Flag a PO that is over its ceiling, nearly spent, or lapsed while still open."""
        today = dt.date.today().isoformat()
        for r in self.cx.execute(
                """SELECT po_number, vendor, grant_code, expires, status, limit_override
                     FROM blanket_pos"""):
            num, vendor, code, expires, status, lim = r
            if lim is None:
                lim = self.cx.execute(
                    "SELECT COALESCE(SUM(total),0) FROM transactions WHERE po_number=? "
                    "AND ledger_role = ?", (num, PO_ROLE_ENC)).fetchone()[0]
            # money added by hand sits on top of the base ceiling, whichever it came from
            added = self.cx.execute(
                "SELECT COALESCE(SUM(amount),0) FROM po_increases WHERE po_number=?",
                (num,)).fetchone()[0]
            if not (lim or 0) and not added:
                self.issue("warning", "purchase orders", num,
                           f"{vendor or 'this PO'} has no ceiling: nothing in the order log "
                           f"carries {num!r}, no limit was entered and nothing has been "
                           f"added to it, so nothing can be drawn down against it")
            drawn = self.cx.execute(
                f"SELECT COALESCE(SUM(total),0) FROM transactions WHERE po_number=? "
                f"AND ledger_role IN {PO_LEDGER}", (num,)).fetchone()[0]
            ceiling = (lim or 0) + (added or 0)
            if ceiling and drawn > ceiling + 0.005:
                self.issue("warning", "purchase orders", num,
                           f"{vendor or 'this PO'} is over its ceiling: ${drawn:,.2f} charged "
                           f"against ${ceiling:,.2f} authorised")
            self.check_po_increases(num, vendor)
            if status == "open" and expires and expires < today:
                self.issue("warning", "purchase orders", num,
                           f"{vendor or 'this PO'} lapsed on {expires} but is still marked open")
            # a PO whose orders land on a different fund than the one it is filed under
            if code:
                other = self.cx.execute(
                    """SELECT DISTINCT g.code FROM transactions t JOIN grants g ON g.id=t.grant_id
                        WHERE t.po_number=? AND t.ledger_role='canonical' AND g.code<>?""",
                    (num, code)).fetchall()
                if other:
                    self.issue("warning", "purchase orders", num,
                               f"filed against {code} but has order lines on "
                               + ", ".join(o[0] for o in other))

    def check_po_increases(self, num, vendor):
        """Flag money added by hand that the order log looks to have recorded as well.

        An increase is entered precisely because the order log did not catch the top-up.
        If a line for the same amount later turns up on the PO anyway, the ceiling has
        been raised twice for one addition. Neither figure can be known to be the
        duplicate, so both are left alone and the clash is reported.
        """
        lines = self.cx.execute(
            "SELECT date_ordered, ROUND(total,2) FROM transactions "
            "WHERE po_number=? AND ledger_role='canonical'", (num,)).fetchall()
        for dated, amount in self.cx.execute(
                "SELECT dated, amount FROM po_increases WHERE po_number=? ORDER BY seq",
                (num,)):
            a, when = round(amount or 0, 2), SPAN.parse_iso(dated)
            for d, total in lines:
                if total != a:
                    continue
                # undated on either side: the amounts alone are enough to be worth saying
                other = SPAN.parse_iso(d)
                if when and other and abs((other - when).days) > 45:
                    continue
                self.issue("warning", "purchase orders", num,
                           f"${a:,.2f} was added to {vendor or 'this PO'} by hand"
                           + (f" on {dated}" if dated else "")
                           + f", and the order log also carries a ${a:,.2f} line on it"
                           + (f" dated {d}" if d else "")
                           + ". If those are the same top-up, the ceiling counts it twice"
                             " - remove the added entry on the POs tab and let the order"
                             " log carry it.")
                break

    def drop_retired_categories(self):
        """Categories that were removed by hand. Nothing should reference them any more."""
        for name in ("Summer Salary",):
            n = self.cx.execute("SELECT COUNT(*) FROM effort WHERE category=?", (name,)).fetchone()[0]
            if n:
                self.cx.execute("UPDATE effort SET category='Salaries & Fringe' WHERE category=?", (name,))
                self.issue("info", "categories", name,
                           f"{n} effort row(s) still referenced the retired {name!r} category; "
                           f"folded into 'Salaries & Fringe'")
            self.cx.execute("DELETE FROM categories WHERE name=? AND NOT EXISTS("
                            "  SELECT 1 FROM budgets WHERE category=?) AND NOT EXISTS("
                            "  SELECT 1 FROM transactions WHERE category=?)", (name, name, name))
        self.cx.commit()

    # default fringe rates observed on the sheet, used when seeding a new salaries.json
    DEFAULT_FRINGE = {"grad": 0.385, "postdoc": 0.253, "pi": 0.253, "staff": 0.30, "tbh": 0.385}

    def build_salary_years(self):
        """Collapse the dated rates into one row per person per fiscal year.

        A year with a single rate - which is every year until someone enters a mid-year
        change - collapses to exactly that rate, so nothing that existed before this
        table moves by a penny. A year with a raise in it becomes the DAY-WEIGHTED
        average of the rates that actually ran, which is what "what did this person cost
        in FY27" honestly means once the answer is no longer a single number.

        Rates are averaged rather than costs so that the fringe and tuition switches
        stay meaningful: a year that charges fringe for part of it reports the fraction
        of the year it was charged for, not a silent yes or no.
        """
        self.cx.execute("DELETE FROM person_salary_fy")
        rows = self.cx.execute(
            """SELECT person_id, fiscal_year, effective_from, base_salary, fringe_rate,
                      apply_fringe, tuition_rate, apply_tuition, notes
                 FROM person_salary
                ORDER BY person_id, fiscal_year, effective_from""").fetchall()
        by = {}
        for r in rows:
            by.setdefault((r[0], r[1]), []).append(r)

        for (pid, fy), group in by.items():
            fy0, fy1 = SPAN.fy_bounds(fy)
            span_days = (fy1 - fy0).days + 1
            # Each rate runs until the next one starts, or to the end of the year.
            starts = []
            for r in group:
                d = SPAN.parse_iso(r[2]) or fy0
                starts.append((max(d, fy0), r))
            starts.sort(key=lambda x: x[0])
            acc = {"base": 0.0, "fringe": 0.0, "tuition": 0.0,
                   "af": 0.0, "at": 0.0}
            total = 0
            for i, (d0, r) in enumerate(starts):
                d1 = starts[i + 1][0] - dt.timedelta(days=1) if i + 1 < len(starts) else fy1
                days = (min(d1, fy1) - d0).days + 1
                if days <= 0:
                    continue
                total += days
                acc["base"] += (r[3] or 0) * days
                acc["fringe"] += (r[4] or 0) * days
                acc["af"] += (1 if r[5] else 0) * days
                acc["tuition"] += (r[6] or 0) * days
                acc["at"] += (1 if r[7] else 0) * days
            if not total:
                total = span_days
                acc = {"base": (group[0][3] or 0) * total, "fringe": (group[0][4] or 0) * total,
                       "af": (1 if group[0][5] else 0) * total,
                       "tuition": (group[0][6] or 0) * total,
                       "at": (1 if group[0][7] else 0) * total}
            self.cx.execute(
                """INSERT INTO person_salary_fy
                   (person_id,fiscal_year,base_salary,fringe_rate,apply_fringe,
                    tuition_rate,apply_tuition,rate_periods,notes)
                   VALUES(?,?,?,?,?,?,?,?,?)""",
                (pid, fy,
                 round(acc["base"] / total, 4),
                 round(acc["fringe"] / total, 8),
                 # a switch that was on for most of the year reads as on; the exact
                 # split is preserved in person_salary and used wherever dates matter
                 1 if acc["af"] / total >= 0.5 else 0,
                 round(acc["tuition"] / total, 8),
                 1 if acc["at"] / total >= 0.5 else 0,
                 len(starts), group[0][8]))

        n_split = sum(1 for g in by.values() if len(g) > 1)
        if n_split:
            self.issue("info", "salaries", "etl/salaries.json",
                       f"{n_split} person-year(s) hold more than one rate; the yearly figures "
                       f"for those are a day-weighted blend of the rates that ran")
        self.cx.commit()

    def load_salaries(self, path):
        """Per-person, per-year salary with explicit fringe/tuition switches.

        On the first run this file does not exist, so it is generated from whatever the
        spreadsheet showed - giving a pre-filled starting point rather than a blank form.
        After that the file is authoritative and the sheet no longer overrides it.
        """
        seeded = False
        if not os.path.exists(path):
            cfg = self._seed_salaries()
            with open(path, "w") as f:
                json.dump(cfg, f, indent=2)
            seeded = True
        else:
            cfg = json.load(open(path))

        defaults = cfg.get("defaults", {}).get("fringe_rate", {}) or self.DEFAULT_FRINGE
        self.cur_fy = int(cfg.get("current_fiscal_year") or current_fiscal_year())
        ignored = 0
        for name, spec in (cfg.get("people") or {}).items():
            row = self.cx.execute(
                "SELECT id, role, start_date FROM people WHERE display_name=?", (name,)).fetchone()
            if not row:
                self.issue("warning", "salaries", "etl/salaries.json",
                           f"salary entry for unknown person {name!r}")
                continue
            pid, role, p_start = row
            # Salary is entered up to the current fiscal year. Someone who has not started
            # yet still needs a rate, so their first year is allowed too.
            by = spec.get("by_year") or {}
            tuition_off = {str(x) for x in (spec.get("tuition_off") or [])}
            limit = self.cur_fy
            fy_start = fy_of_date(p_start)
            if fy_start and fy_start > limit:
                limit = fy_start
            if by and not any(int(y) <= limit for y in by):
                limit = min(int(y) for y in by)      # keep one year as the projection base
            base_fringe = spec.get("fringe_rate")
            if base_fringe is None:
                base_fringe = defaults.get(role, 0.0)
            base_tuition = spec.get("tuition_rate")
            if base_tuition is None:
                base_tuition = (cfg.get("defaults", {}).get("tuition_rate", {})
                                or self.DEFAULT_TUITION).get(role, 0.0)
            for y, entry in by.items():
                if int(y) > limit:
                    ignored += 1
                    continue
                fy = int(y)
                fy_begin = str(SPAN.fy_bounds(fy)[0])
                # A year holds either one rate or several. The shapes, oldest first:
                #   40500                      a base salary for the whole year
                #   {"base": 40500, ...}       the same, overriding fringe/tuition rates
                #   [{...}, {"from": ...}]     a rate, then changes at exact dates
                # The list is what makes a mid-year raise expressible; the first entry
                # runs from the start of the fiscal year unless it says otherwise.
                entries = entry if isinstance(entry, list) else [entry]
                seen_dates = set()
                for n, e in enumerate(entries):
                    if isinstance(e, dict):
                        base = e.get("base")
                        fringe = e.get("fringe_rate", base_fringe)
                        tuition = e.get("tuition_rate", base_tuition)
                        af = e.get("apply_fringe", spec.get("apply_fringe", True))
                        at = e.get("apply_tuition", spec.get("apply_tuition", False))
                        eff = (e.get("from") or e.get("effective_from") or "").strip() or None
                    else:
                        base = e
                        fringe, tuition = base_fringe, base_tuition
                        af = spec.get("apply_fringe", True)
                        at = spec.get("apply_tuition", False)
                        eff = None
                    if eff is None:
                        eff = fy_begin
                    elif SPAN.parse_iso(eff) is None:
                        self.issue("error", "salaries", f"{name} {fy_label(fy)}",
                                   f"{eff!r} is not a date, so this rate change was skipped")
                        continue
                    elif SPAN.fy_of(eff) != fy:
                        self.issue("warning", "salaries", f"{name} {fy_label(fy)}",
                                   f"a rate change dated {eff} falls in {fy_label(SPAN.fy_of(eff))}, "
                                   f"not the year it is filed under; it was moved there")
                        fy = SPAN.fy_of(eff)
                    if eff in seen_dates:
                        self.issue("warning", "salaries", f"{name} {fy_label(fy)}",
                                   f"two rates both start on {eff}; the later one wins")
                    seen_dates.add(eff)
                    if str(y) in tuition_off:
                        at = False
                    # Tuition remission applies to graduate students only.
                    if role not in ("grad", "tbh") and at:
                        at = False
                        self.issue("warning", "salaries", f"{name} {fy_label(fy)}",
                                   f"tuition was switched on for a {role or 'person with no role'} - "
                                   f"tuition applies to graduate students only, so it was ignored")
                    self.cx.execute(
                        """INSERT OR REPLACE INTO person_salary
                           (person_id,fiscal_year,effective_from,base_salary,fringe_rate,
                            apply_fringe,tuition_rate,apply_tuition,notes)
                           VALUES(?,?,?,?,?,?,?,?,?)""",
                        (pid, fy, eff, float(base or 0), float(fringe or 0),
                         1 if af else 0, float(tuition or 0), 1 if at else 0,
                         spec.get("notes")))
                    fy = int(y)          # a moved row must not drag the rest of the year
        self.cx.commit()
        self.build_salary_years()
        if ignored:
            self.issue("info", "salaries", "etl/salaries.json",
                       f"ignored {ignored} salary year(s) beyond the current fiscal year "
                       f"({fy_label(self.cur_fy)}) - those years are projected forward instead")
        for nm, sp2 in (cfg.get("people") or {}).items():
            for yy, ee in (sp2.get("by_year") or {}).items():
                if isinstance(ee, dict):
                    diffs = [k for k in ("fringe_rate", "tuition_rate", "apply_fringe", "apply_tuition")
                             if k in ee and ee[k] != sp2.get(k)]
                    if diffs:
                        self.issue("info", "salaries", f"{nm} {fy_label(int(yy))}",
                                   "overrides " + ", ".join(diffs) + " for this year only")
            off = sorted(str(x) for x in (sp2.get("tuition_off") or []))
            if off and sp2.get("apply_tuition"):
                self.issue("info", "salaries", nm,
                           f"tuition waived in {', '.join(fy_label(int(v)) for v in off)}")
        if seeded:
            self.issue("info", "salaries", "etl/salaries.json",
                       "created from the spreadsheet's observed salary and fringe figures - "
                       "edit it there (or in the app) from now on")
        self._check_salaries()

    def _seed_salaries(self):
        """Build a salaries.json from what the Salaries & Fringe tab showed."""
        cur_fy = current_fiscal_year()
        people = {}
        for pid, name, role in self.cx.execute(
                "SELECT id, display_name, role FROM people WHERE role IS NOT NULL"):
            years = {}
            rates = []
            for y, sem, sal, fr in self.cx.execute(
                    "SELECT cal_year, semester, MAX(salary), MAX(fringe) FROM salary_profile "
                    "WHERE person_id=? GROUP BY cal_year, semester ORDER BY cal_year", (pid,)):
                if not sal:
                    continue
                for fy in fiscal_years_of(y, sem):
                    if fy > cur_fy:          # later years are projected, not stored
                        continue
                    years[str(fy)] = max(years.get(str(fy), 0), round(sal, 2))
                if fr:
                    rates.append(fr / sal)
            if not years:
                continue
            # the sheet's own rate if it is consistent, otherwise the role default
            rate = round(sum(rates) / len(rates), 4) if rates else self.DEFAULT_FRINGE.get(role, 0.0)
            people[name] = {
                "apply_fringe": bool(rates),
                "fringe_rate": rate,
                "apply_tuition": False,
                "tuition": 0,
                "by_year": years,
            }
        return {
            "_comment": ("Per-person salary by year. 'fringe_rate' is a fraction of base salary. "
                         "Keys under by_year are FISCAL years: FY runs 1 July - 30 June and is named "
                         "for the year it ends, so 2027 means Jul 2026 - Jun 2027. A summer term "
                         "straddles 1 July: 1.5 months (half May + June) fall in the earlier fiscal "
                         "year and 1.5 (July + half August) in the later one. "
                         "Set apply_fringe/apply_tuition to control whether each is added on top. "
                         "'tuition' is an annual dollar amount, prorated by person-months like salary. "
                         "Enter salary only up to the CURRENT fiscal year - later years are projected "
                         "forward at the latest rate on file, so there is nothing to maintain. "
                         "Generated from the spreadsheet on first import; authoritative from then on."),
            "defaults": {"fringe_rate": dict(self.DEFAULT_FRINGE)},
            "current_fiscal_year": cur_fy,
            "people": people,
        }

    def _check_salaries(self):
        for name, role, y, base, rate, af in self.cx.execute(
                "SELECT p.display_name, p.role, ps.fiscal_year, ps.base_salary, ps.fringe_rate, ps.apply_fringe "
                "FROM person_salary ps JOIN people p ON p.id=ps.person_id ORDER BY p.display_name, ps.fiscal_year"):
            if base <= 0:
                self.issue("warning", "salaries", f"{name} {fy_label(y)}",
                           f"base salary is {base} - nothing to charge")
            if not af:
                self.issue("warning", "salaries", f"{name} {fy_label(y)}",
                           f"fringe is switched OFF, so this person costs base salary only "
                           f"({base:,.0f}/yr). Confirm that is right.")
            elif rate <= 0:
                self.issue("warning", "salaries", f"{name} {fy_label(y)}",
                           "fringe is switched on but the rate is 0")
            exp = self.DEFAULT_FRINGE.get(role)
            if af and exp and rate > 0 and abs(rate - exp) > 0.02:
                self.issue("info", "salaries", f"{name} {fy_label(y)}",
                           f"fringe rate {rate:.1%} differs from the usual {role} rate of {exp:.1%}")
        for name, y, sem in self.cx.execute(
                """SELECT p.display_name, e.cal_year, e.semester FROM effort e
                   JOIN people p ON p.id=e.person_id
                   WHERE (e.pm_salary>0 OR e.salary_fringe>0)
                   GROUP BY p.display_name, e.cal_year, e.semester"""):
            # a fiscal year past the current one is covered by the forward projection
            need = [fy for fy in fiscal_years_of(y, sem) if fy <= self.cur_fy]
            have = [fy for fy in need if self.cx.execute(
                """SELECT 1 FROM person_salary ps JOIN people p ON p.id=ps.person_id
                   WHERE p.display_name=? AND ps.fiscal_year=?""", (name, fy)).fetchone()]
            missing = [fy for fy in need if fy not in have]
            if missing:
                which = ", ".join(fy_label(f) for f in missing)
                extra = (" (a summer term spans two fiscal years)" if sem == "Summer" else "")
                self.issue("info", "salaries", f"{name} {sem} {y}",
                           f"no salary on file for {which}, so this semester cannot be fully "
                           f"costed{extra}")
        # salary should cover a person's whole time in the lab
        for name, role, sd, ed in self.cx.execute(
                "SELECT display_name, role, start_date, end_date FROM people "
                "WHERE role IN ('grad','postdoc','staff','pi') AND start_date IS NOT NULL"):
            fys = [r[0] for r in self.cx.execute(
                "SELECT ps.fiscal_year FROM person_salary ps JOIN people p ON p.id=ps.person_id "
                "WHERE p.display_name=? ORDER BY 1", (name,))]
            if not fys:
                continue
            want_lo = fy_of_date(sd)
            want_hi = fy_of_date(ed) if ed else None
            if want_lo and want_lo < min(fys):
                gap = min(fys) - want_lo
                self.issue("error", "salaries", f"{name}",
                           f"started {sd} ({fy_label(want_lo)}) but the earliest salary on file is "
                           f"{fy_label(min(fys))} - {gap} fiscal year(s) of their time is uncosted")
            if want_hi and want_hi > max(fys) and max(fys) < self.cur_fy:
                self.issue("warning", "salaries", f"{name}",
                           f"expected to stay until {ed} ({fy_label(want_hi)}) but salary stops at "
                           f"{fy_label(max(fys))}, before the current fiscal year "
                           f"({fy_label(self.cur_fy)}) - fill it in so the projection has a base")
            missing = [y for y in range(min(fys), min(max(fys), self.cur_fy) + 1) if y not in fys]
            if missing:
                shown = ", ".join(fy_label(y) for y in missing[:6])
                more = f" and {len(missing) - 6} more" if len(missing) > 6 else ""
                self.issue("warning", "salaries", f"{name}",
                           f"no salary for {shown}{more} - a gap inside their record")
        # people with effort but no salary on file
        for name, in self.cx.execute(
                """SELECT DISTINCT p.display_name FROM effort e JOIN people p ON p.id=e.person_id
                   WHERE NOT EXISTS(SELECT 1 FROM person_salary ps WHERE ps.person_id=p.id)"""):
            self.issue("warning", "salaries", name,
                       "has effort assigned but no salary on file, so their cost cannot be computed")

    def check_travel_permission(self):
        """Travel charged to an award that does not permit it."""
        for code, name, n, amt in self.cx.execute("""
                SELECT g.code, g.name, COUNT(*), ROUND(SUM(tr.total),2)
                FROM travel tr JOIN grants g ON g.id=tr.grant_id
                WHERE g.travel_allowed=0 GROUP BY g.code"""):
            self.issue("error", "travel", code,
                       f"{n} trip(s) totalling ${amt:,.2f} are charged to {name}, which does not "
                       f"permit travel - move them or lift the restriction")
        for code, name in self.cx.execute(
                "SELECT code, name FROM grants WHERE status='active' AND travel_allowed=1 "
                "AND NOT EXISTS(SELECT 1 FROM grant_budgets b WHERE b.grant_code=code AND b.travel>0)"):
            self.issue("info", "travel", code,
                       f"{name} permits travel but has no travel budget set on any year")

    def check_grant_budgets(self):
        """The per-year budgets should add up to the award, and no year should overrun."""
        for code, name, start in self.cx.execute(
                "SELECT code, name, starting_balance FROM grants WHERE status='active'"):
            row = self.cx.execute(
                "SELECT COUNT(*), COALESCE(SUM(salary + supplies),0) FROM grant_budgets "
                "WHERE grant_code=?", (code,)).fetchone()
            n, total = row
            if not n:
                self.issue("info", "budgets", code,
                           f"{name} has no per-year budget set - set one on the grant page to get "
                           f"an over-budget warning")
                continue
            if start and abs(total - start) > 0.5:
                self.issue("warning", "budgets", code,
                           f"{name}: the per-year budgets add to ${total:,.2f} but the award was "
                           f"imported as ${start:,.2f} - a ${total - start:+,.2f} difference. The "
                           f"budget total is what the app now treats as the award.")

    def check_grant_periods(self):
        """Spending or effort that falls outside a grant's award period."""
        sem_start = {k: f"{v[0][0]:02d}-{v[0][1]:02d}" for k, v in SEM_BOUNDS().items()}
        sem_end   = {k: f"{v[1][0]:02d}-{v[1][1]:02d}" for k, v in SEM_BOUNDS().items()}
        for code, name, sd, ed in self.cx.execute(
                "SELECT code, name, start_date, end_date FROM grants "
                "WHERE start_date IS NOT NULL OR end_date IS NOT NULL"):
            for src, n, amt, lo, hi in self.cx.execute("""
                    SELECT t.source, COUNT(*), ROUND(SUM(t.total),2), MIN(t.date_ordered), MAX(t.date_ordered)
                    FROM transactions t JOIN grants g ON g.id=t.grant_id
                    WHERE g.code=? AND t.ledger_role='canonical' AND t.date_ordered IS NOT NULL
                      AND ((? IS NOT NULL AND t.date_ordered < ?) OR (? IS NOT NULL AND t.date_ordered > ?))
                    GROUP BY t.source""", (code, sd, sd, ed, ed)):
                self.issue("error", "grant periods", f"{code} / {src}",
                           f"{n} line(s) totalling ${amt:,.2f} dated {lo}..{hi} fall outside "
                           f"{name}'s award period ({sd or 'open'} to {ed or 'open'})")
            for y, sem, pm, dollars in self.cx.execute("""
                    SELECT e.cal_year, e.semester, SUM(e.pm_salary), SUM(e.salary_fringe)
                    FROM effort e JOIN grants g ON g.id=e.grant_id
                    WHERE g.code=? GROUP BY e.cal_year, e.semester""", (code,)):
                if sem not in SEM_BOUNDS():
                    continue
                t_lo, t_hi = f"{y}-{sem_start[sem]}", f"{y}-{sem_end[sem]}"
                if (sd and t_hi < sd) or (ed and t_lo > ed):
                    self.issue("error", "grant periods", f"{code} {sem} {y}",
                               f"{pm or 0:g} person-months (${dollars or 0:,.2f}) assigned in a term "
                               f"outside {name}'s award period ({sd or 'open'} to {ed or 'open'})")
        for code, name in self.cx.execute(
                "SELECT code, name FROM grants WHERE status='active' AND start_date IS NULL"):
            self.issue("info", "grant periods", code,
                       f"{name} has no award period set - set one on the grant page so spending "
                       f"outside it can be spotted")

    def check_supply_coverage(self):
        """Funds that carry a person's supply allocation without paying their salary."""
        rows = list(self.cx.execute(
            """SELECT COALESCE(g.code, e.grant_code_raw) src, p.display_name, COUNT(*) n,
                      ROUND(SUM(e.pm_supplies),2) pm
               FROM effort e JOIN people p ON p.id=e.person_id
               LEFT JOIN grants g ON g.id=e.grant_id
               WHERE e.covers='supplies' GROUP BY src, p.display_name ORDER BY pm DESC"""))
        for src, who, n, pm in rows:
            self.issue("info", "supply coverage", str(src),
                       f"covers supplies only for {who} - {pm:g} person-months across {n} semester(s), "
                       f"no salary charged")
        # a person whose supplies are covered by a fund that pays them nothing, in a semester
        # where nothing pays their salary either
        for who, y, sem in self.cx.execute(
                """SELECT p.display_name, e.cal_year, e.semester
                   FROM effort e JOIN people p ON p.id=e.person_id
                   WHERE e.covers='supplies'
                     AND NOT EXISTS(SELECT 1 FROM effort e2 WHERE e2.person_id=e.person_id
                        AND e2.cal_year=e.cal_year AND e2.semester=e.semester
                        AND e2.covers IN ('salary','both') AND (e2.pm_salary>0 OR e2.salary_fringe>0))
                   GROUP BY p.display_name, e.cal_year, e.semester"""):
            self.issue("warning", "supply coverage", f"{who} {sem} {y}",
                       "a fund covers their supplies but nothing covers their salary that semester")

    def check_person_dates(self):
        """Effort or salary that falls outside a person's start/end window."""
        sem_start = {k: f"{v[0][0]:02d}-{v[0][1]:02d}" for k, v in SEM_BOUNDS().items()}
        sem_end   = {k: f"{v[1][0]:02d}-{v[1][1]:02d}" for k, v in SEM_BOUNDS().items()}
        for name, sd, ed, y, sem, pm in self.cx.execute(
                """SELECT p.display_name, p.start_date, p.end_date, e.cal_year, e.semester, e.pm_salary
                   FROM effort e JOIN people p ON p.id=e.person_id
                   WHERE (p.start_date IS NOT NULL OR p.end_date IS NOT NULL)
                     AND (e.pm_salary > 0 OR e.salary_fringe > 0)"""):
            lo, hi = f"{y}-{sem_start[sem]}", f"{y}-{sem_end[sem]}"
            if sd and hi < sd:
                self.issue("error", "person dates", f"{name} {sem} {y}",
                           f"{pm or 0:g} person-months assigned before their start date {sd}")
            if ed and lo > ed:
                self.issue("error", "person dates", f"{name} {sem} {y}",
                           f"{pm or 0:g} person-months assigned after their expected end date {ed}")
        # A missing end date is a legitimate answer (indefinite), so only a missing START
        # date is worth chasing - without it nothing can be bounded.
        for name, in self.cx.execute(
                "SELECT display_name FROM people "
                "WHERE role IN ('grad','postdoc','staff','pi') AND start_date IS NULL"):
            self.issue("info", "person dates", name,
                       "no start date recorded - set it in the app so out-of-window salary "
                       "can be spotted")

    def check_person_month_sources(self):
        """Flag over-drawn person-month sources, and any code that names no source at all."""
        for r in self.cx.execute(
                "SELECT code, name, total_person_months, used_person_months, remaining_person_months "
                "FROM v_pool_usage"):
            code, name, tot, used, rem = r
            if tot is None:
                continue
            if rem is not None and rem < -0.001:
                self.issue("error", "funding sources", code,
                           f"{name}: {used:g} person-months assigned but only {tot:g} available "
                           f"- over-drawn by {-rem:g}")
            elif rem is not None and abs(rem) < 0.001:
                self.issue("warning", "funding sources", code,
                           f"{name}: fully drawn - all {tot:g} person-months are assigned, "
                           f"nothing left to fall back on")
            elif rem is not None and rem < tot * 0.2:
                self.issue("info", "funding sources", code,
                           f"{name}: only {rem:g} of {tot:g} person-months left")
        # Now that grants and person-month sources share one table, a row still stuck on a
        # raw code resolves to NOTHING at all - it is not a grant and not a declared
        # source. That is the only case left worth warning about.
        for r in self.cx.execute("""SELECT grant_code_raw code, COUNT(*) n, SUM(pm_salary) pm
                FROM effort WHERE grant_id IS NULL AND grant_code_raw IS NOT NULL
                  AND grant_code_raw <> 'N/A' GROUP BY grant_code_raw"""):
            self.issue("warning", "funding sources", r[0],
                       f"{r[1]} assignment(s) ({r[2] or 0:g} person-months) charge {r[0]!r}, which is "
                       f"not a funding source the app knows about - add it in the app, or to "
                       f"etl/funding_sources.json if it is awarded in person-months")

    def load_main(self, wb):
        """The 'Main ' tab: grant registry with balances."""
        ws = wb["Main "]
        block = 0
        for r in range(1, ws.max_row + 1):
            a = txt(ws.cell(r, 1).value)
            if a == "Project":
                block += 1
                continue
            if not a:
                continue
            if txt(ws.cell(r, 2).value) in getattr(self, "ignore_grants", set()):
                continue
            name, code = a, self.canon_code(ws.cell(r, 2).value)
            start, cur = num(ws.cell(r, 3).value), num(ws.cell(r, 4).value)
            if not code:
                continue
            gid = self.grant_by_code.get(code)
            if gid:
                self.cx.execute("UPDATE grants SET name=?, starting_balance=COALESCE(starting_balance,?) WHERE id=?",
                                (name, start, gid))
            else:
                # On 'Main' the grants are laid out in unlabeled blocks separated by blank
                # rows, and nothing on the sheet says which block means what. A grant that
                # appears only here - with no dedicated tab - cannot be assumed to be awarded.
                gid = self.cx.execute(
                    "INSERT INTO grants(code,name,status,starting_balance,source_sheet,notes) VALUES(?,?,?,?,?,?)",
                    (code, name, "unconfirmed", start, "Main",
                     f"listed on 'Main' (block {block}) with no dedicated tab; awarded vs. submitted is unknown")
                ).lastrowid
                self.grant_by_code[code] = gid
                self.issue("error", "grants", f"Main!row{r}",
                           f"{name} (${start:,.0f}) appears only on 'Main' with no tab and no spending. "
                           f"'Main' has {block} unlabeled blocks - cannot tell if this is awarded or just submitted. "
                           f"Left as status='unconfirmed' so it is kept out of runway totals.")
            if cur and start and abs(cur - start) < 0.01 and start > 0:
                self.issue("info", "grants", f"Main!row{r}",
                           f"{name}: current balance equals starting balance - never drawn down, or not updated")

    def load_grant_tab(self, wb, tab, name, status):
        ws = wb[tab]
        code = self.canon_code(ws.cell(1, 2).value)
        if code in getattr(self, "ignore_grants", set()):
            return
        # starting balance sits in the cell after the "Starting Balance" label on row 1
        start_bal = None
        for c in range(1, ws.max_column + 1):
            if txt(ws.cell(1, c).value) == "Starting Balance":
                start_bal = num(ws.cell(1, c + 1).value)
                break
        if not code:
            self.issue("error", "grants", f"{tab}!B1", "no project number on tab")
            return
        gid = self.grant_by_code.get(code)
        # A tab may collide with one already loaded from another tab (copy/paste leftovers).
        if gid:
            owner = self.cx.execute("SELECT source_sheet,name FROM grants WHERE id=?", (gid,)).fetchone()
            if owner[0] not in (None, "Main", "inferred", tab):
                self.issue("error", "grants", f"{tab}!B1",
                           f"project number {code!r} is already used by tab {owner[0]!r} ({owner[1]}); "
                           f"'{tab}' is almost certainly a copy that was never renumbered")
                code = f"{code}__{tab}"
                gid = None
        if gid:
            self.cx.execute("UPDATE grants SET name=?,status=?,source_sheet=? WHERE id=?",
                            (name, status, tab, gid))
            prev = self.cx.execute("SELECT starting_balance FROM grants WHERE id=?", (gid,)).fetchone()[0]
            if prev is not None and start_bal is not None and abs(prev - start_bal) > 0.5:
                self.issue("error", "grants", f"{tab}!row1",
                           f"{name}: starting balance {start_bal:,.2f} on tab disagrees with {prev:,.2f} on Main")
            else:
                self.cx.execute("UPDATE grants SET starting_balance=? WHERE id=?", (start_bal, gid))
        else:
            gid = self.cx.execute(
                "INSERT INTO grants(code,name,status,starting_balance,source_sheet) VALUES(?,?,?,?,?)",
                (code, name, status, start_bal, tab)).lastrowid
            self.grant_by_code[code] = gid

        # walk the tab, one block per award period
        period = 0
        r = 1
        while r <= ws.max_row:
            if txt(ws.cell(r, 1).value) != "Year":
                r += 1
                continue
            # header: map column -> category
            colmap = {}
            for c in range(3, ws.max_column + 1):
                h = txt(ws.cell(r, c).value)
                # the budget table ends at "Total Spend" - columns beyond it belong to
                # unrelated side tables pasted alongside (per-month cost notes, scratch maths)
                if h == "Total Spend":
                    break
                if not h or h == "Projected Balance" or h.startswith("Column"):
                    continue
                if h == "Person-Months":
                    colmap[c] = "__pm__"
                else:
                    colmap[c] = self.category(h)
            period += 1
            gy = self.cx.execute("INSERT INTO grant_years(grant_id,period_no) VALUES(?,?)",
                                 (gid, period)).lastrowid
            r += 1
            labels = []
            while r <= ws.max_row:
                a = ws.cell(r, 1).value
                atx = txt(a)
                if atx == "Year":
                    break
                if atx in ("Annual Total", "Budget", "Current Budget"):
                    if atx != "Annual Total":
                        for c, cat in colmap.items():
                            if cat == "__pm__":
                                continue
                            amt = num(ws.cell(r, c).value)
                            self.cx.execute(
                                "INSERT OR REPLACE INTO budgets(grant_year_id,category,amount) VALUES(?,?,?)",
                                (gy, cat, amt))
                    r += 1
                    continue
                if atx is None:
                    r += 1
                    if txt(ws.cell(r, 1).value) if r <= ws.max_row else None:
                        continue
                    continue
                y, err = clean_year(a)
                sem = txt(ws.cell(r, 2).value)
                if y is None or sem not in SEMESTERS():
                    r += 1
                    continue
                labels.append(y)
                for c, cat in colmap.items():
                    if cat == "__pm__":
                        continue
                    amt = num(ws.cell(r, c).value)
                    if amt:
                        self.cx.execute(
                            "INSERT OR REPLACE INTO planned_spend"
                            "(grant_year_id,cal_year,semester,category,amount) VALUES(?,?,?,?,?)",
                            (gy, y, sem, cat, amt))
                r += 1
            if labels:
                lo, hi = min(labels), max(labels)
                self.cx.execute("UPDATE grant_years SET label=? WHERE id=?",
                                (f"{lo}-{str(hi)[2:]}" if hi != lo else str(lo), gy))

    def load_transactions(self, wb, tab, source, ledger_role="canonical"):
        ws = wb[tab]
        hdr = {txt(c.value): i + 1 for i, c in enumerate(ws[1]) if txt(c.value)}
        need = ("Order #", "Item", "Total Price", "Project Number")
        if not all(k in hdr for k in ("Order #", "Total Price")):
            self.issue("error", "transactions", tab, f"unexpected header: {list(hdr)}")
            return
        g = lambda row, key: ws.cell(row, hdr[key]).value if key in hdr else None
        for r in range(2, ws.max_row + 1):
            if g(r, "Order #") is None and not txt(g(r, "Item") if "Item" in hdr else None):
                continue
            iso, derr = as_date(g(r, "Date Ordered"))
            if derr:
                self.issue(derr[0], "transactions", f"{tab}!row{r}", derr[1])
            rcv, _ = as_date(g(r, "Date Received"))
            y, yerr = clean_year(g(r, "Year"), iso)
            if yerr:
                self.issue(yerr[0], "transactions", f"{tab}!row{r}", yerr[1])
            sem = txt(g(r, "Semester")) or semester_of(iso)
            if sem not in SEMESTERS():
                sem = semester_of(iso)
            pid, raw = self.person(g(r, "Requestor") or g(r, "Lab Member"))
            qty, unit, fees = num(g(r, "Quantity")), num(g(r, "Price/item")), num(g(r, "Shipping/Fees"))
            total = num(g(r, "Total Price"))
            exp = qty * unit + fees
            if qty and unit and abs(exp - total) > 0.02:
                self.issue("error", "transactions", f"{tab}!row{r}",
                           f"total {total:,.2f} != qty*price+fees ({exp:,.2f}) for {txt(g(r,'Item'))!r}")
            code = txt(g(r, "Project Number"))
            if code and code.upper() == "CANCELLED":
                self.issue("info", "transactions", f"{tab}!row{r}", "project number is 'CANCELLED'")
            self.cx.execute("""INSERT INTO transactions
                (order_no,item,person_id,vendor,catalog_no,link,quantity,unit_price,fees,total,
                 category,grant_id,date_ordered,date_received,po_number,cal_year,semester,source,source_row,
                 ledger_role)
                VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                (int(num(g(r, "Order #"))) or None, txt(g(r, "Item")), pid, txt(g(r, "Vendor")),
                 txt(g(r, "Catalog #")), txt(g(r, "Link")), qty or None, unit or None, fees, total,
                 self.category(txt(g(r, "Category"))), self.grant(code), iso, rcv,
                 txt(g(r, "PO#") or g(r, "PO #")), y, sem, source, r, ledger_role))

    def load_all_orders(self, wb, tab="All Orders"):
        """The consolidated order log: every order the lab has placed, once each.

        The Orders workbook keeps a tab per vendor as well as its own New Orders log, and
        the same purchase appears on both - which is why this importer used to read the
        vendor tabs as `vendor_detail`, counted nowhere, their overlap with New Orders
        unverified. The sheet now consolidates all of it into `All Orders`: one row per
        order, carrying the vendor tabs' line-item detail AND the project number that only
        New Orders used to have. So this is the only order log the app reads. Loading the
        tabs it is built from as well would count every order twice.

        The one thing to know about it: it is a REFRESHED COPY of those tabs, not a live
        formula, so it can lag them. `check_all_orders` compares the two and says so.
        """
        if tab not in wb.sheetnames:
            self.issue("error", "orders", tab,
                       "the consolidated order tab is missing, so no orders were loaded")
            return 0
        ws = wb[tab]
        hdr = {txt(c.value): i + 1 for i, c in enumerate(ws[1]) if txt(c.value)}
        if not all(k in hdr for k in ("Item", "Total")):
            self.issue("error", "orders", tab, f"unexpected header: {list(hdr)}")
            return 0
        g = lambda row, key: ws.cell(row, hdr[key]).value if key in hdr else None
        n = 0
        for r in range(2, ws.max_row + 1):
            item = txt(g(r, "Item"))
            raw_total = g(r, "Total")
            if not item and txt(raw_total) is None:
                continue
            iso, derr = as_date(g(r, "Date Ordered"))
            if derr:
                self.issue(derr[0], "orders", f"{tab}!row{r}", derr[1])
            elif not iso:
                self.issue("warning", "orders", f"{tab}!row{r}",
                           f"{item!r} has no order date, so it is left out of anything "
                           f"counted by year")
            if item and txt(raw_total) is None:
                self.issue("warning", "orders", f"{tab}!row{r}",
                           f"{item!r} has no price, so it counts as $0 - fill it in once "
                           f"the vendor has invoiced it")
            rcv, _ = as_date(g(r, "Date Received"))
            y, _ = clean_year(None, iso)
            code = txt(g(r, "Fund"))
            if code and code.upper() == "CANCELLED":
                self.issue("info", "orders", f"{tab}!row{r}", "fund is 'CANCELLED'")
            pid, _ = self.person(g(r, "Requestor"))
            ref = txt(g(r, "Order #"))
            try:
                order_no = int(float(ref)) if ref is not None else None
            except (TypeError, ValueError):
                order_no = None          # a vendor reference, not a number; kept in order_ref
            self.cx.execute("""INSERT INTO transactions
                (order_no,order_ref,item,person_id,vendor,link,total,category,grant_id,
                 date_ordered,date_received,po_number,cal_year,semester,source,origin,status,
                 source_row,ledger_role)
                VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                (order_no, ref, item, pid, txt(g(r, "Vendor")), txt(g(r, "Link")),
                 num(raw_total), self.category(txt(g(r, "Category"))), self.grant(code),
                 iso, rcv, txt(g(r, "PO#") or g(r, "PO #")), y, semester_of(iso),
                 tab, txt(g(r, "Source")), txt(g(r, "Status")), r,
                 # Raising a PO is not spending. Counting the ceiling as well as the
                 # orders drawn against it would be the same money twice.
                 PO_ROLE_ENC if txt(g(r, "Category")) == PO_CATEGORY else "canonical"))
            n += 1
        self.cx.commit()
        self.issue("info", "orders", tab, f"{n} order line(s) read from the consolidated log")
        return n

    def check_all_orders(self, wb, tab="All Orders"):
        """Warn when the consolidated tab has drifted from the tabs it is built from.

        `All Orders` is refreshed rather than computed live, so an edit to a vendor tab
        reaches it only on the next refresh. Until then the app counts the older figure.
        Nothing can fix that from here, but it can be said out loud instead of quietly
        producing a total that is a few dollars short.
        """
        if tab not in wb.sheetnames:
            return
        ws = wb[tab]
        hdr = {txt(c.value): i + 1 for i, c in enumerate(ws[1]) if txt(c.value)}
        if "Source" not in hdr or "Total" not in hdr:
            return
        claim = {}
        for r in range(2, ws.max_row + 1):
            src = txt(ws.cell(r, hdr["Source"]).value)
            if not src:
                continue
            c, a = claim.get(src, (0, 0.0))
            claim[src] = (c + 1, a + num(ws.cell(r, hdr["Total"]).value))
        for src, (vtab, name_col, price_col) in VENDOR_TABS.items():
            if vtab not in wb.sheetnames:
                continue
            vs = wb[vtab]
            vh = {txt(c.value): i + 1 for i, c in enumerate(vs[1]) if txt(c.value)}
            cnt, amt = 0, 0.0
            for r in range(2, vs.max_row + 1):
                nm = txt(vs.cell(r, vh[name_col]).value) if name_col in vh else None
                pv = vs.cell(r, vh[price_col]).value if price_col in vh else None
                if not nm and txt(pv) is None:
                    continue
                cnt += 1
                amt += num(pv)
            got_n, got_a = claim.get(src, (0, 0.0))
            if cnt != got_n or abs(amt - got_a) > 0.005:
                self.issue("warning", "orders", tab,
                           f"the {vtab!r} tab holds {cnt} line(s) worth ${amt:,.2f}, but "
                           f"`{tab}` carries {got_n} worth ${got_a:,.2f} for it - the "
                           f"consolidated tab has not caught up, and the app is counting "
                           f"its figure. Refresh it in the sheet.")

    def load_travel(self, wb, override_path=None):
        """The sheet's Travel & Lab Events tab. A row may be corrected or hidden from the
        app; the corrections live in etl/travel.json and the sheet is left alone."""
        ov, suppress = {}, set()
        if override_path and os.path.exists(override_path):
            cfg = json.load(open(override_path))
            ov = {str(k): v for k, v in (cfg.get("overrides") or {}).items()}
            suppress = {str(x) for x in (cfg.get("suppress_rows") or [])}
        ws = wb["Travel & Lab Events"]
        hrow = next(r for r in range(1, 10) if txt(ws.cell(r, 1).value) == "Trip")
        hdr = {txt(ws.cell(hrow, c).value): c for c in range(1, ws.max_column + 1) if txt(ws.cell(hrow, c).value)}
        for r in range(hrow + 1, ws.max_row + 1):
            trip = txt(ws.cell(r, hdr["Trip"]).value)
            if not trip:
                continue
            if str(r) in suppress:
                self.issue("info", "travel", f"Travel & Lab Events!row{r}",
                           f"{trip!r} hidden from the app")
                continue
            o = ov.get(str(r)) or {}
            sd, e1 = as_date(ws.cell(r, hdr["Start Date"]).value)
            ed, e2 = as_date(ws.cell(r, hdr["End Date"]).value)
            for e in (e1, e2):
                if e:
                    self.issue(e[0], "travel", f"Travel & Lab Events!row{r}", f"{trip}: {e[1]}")
            if sd and ed and ed < sd:
                self.issue("error", "travel", f"Travel & Lab Events!row{r}",
                           f"{trip}: end date {ed} is before start date {sd}")
            raw = txt(ws.cell(r, hdr["Traveller"]).value)
            pid, _ = (None, None) if (raw or "").lower() in ("lab", "") else self.person(raw)
            y, _ = clean_year(ws.cell(r, hdr["Year"]).value, sd)
            f = lambda k: num(ws.cell(r, hdr[k]).value) if k in hdr else 0
            # anything the app has corrected wins over the sheet
            if o:
                trip = txt(o.get("trip")) or trip
                if o.get("traveller") is not None:
                    raw = txt(o.get("traveller"))
                    pid, _ = self.person(raw) if raw else (None, None)
                if o.get("start_date") is not None:
                    sd, _ = as_date(o.get("start_date"))
                if o.get("end_date") is not None:
                    ed, _ = as_date(o.get("end_date"))
                if sd:
                    y, _ = clean_year(o.get("cal_year") or y, sd)
            def amt(key, sheet_col):
                return float(o[key]) if key in o and o[key] is not None else f(sheet_col)
            parts = (amt("airfare", "Airfare"), amt("ground", "Ground Transportation"),
                     amt("lodging", "Lodging"), amt("registration", "Registration"),
                     amt("food", "Restaurants/Food"), amt("other", "Other"))
            total = round(sum(parts), 2) if o else f("Total")
            code = (o.get("grant_code") if "grant_code" in o
                    else txt(ws.cell(r, hdr["Project Number"]).value))
            self.cx.execute("""INSERT INTO travel
                (trip,person_id,traveller_raw,location,start_date,end_date,cal_year,semester,
                 airfare,ground,lodging,registration,food,other,total,grant_id,source_row,notes)
                VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                (trip, pid, raw, txt(o.get("location")) if o.get("location") is not None
                     else txt(ws.cell(r, hdr["Location"]).value), sd, ed, y,
                 txt(ws.cell(r, hdr["Semester"]).value) or semester_of(sd),
                 parts[0], parts[1], parts[2], parts[3], parts[4], parts[5], total,
                 self.grant(code), r, txt(o.get("notes"))))
            if o:
                self.issue("info", "travel", f"Travel & Lab Events!row{r}",
                           f"{trip!r} corrected in the app; the sheet is unchanged")

    def load_effort(self, wb, clear_assignments=False):
        """Salaries & Fringe: one block of (year,semester) rows per person, cols A-M.
        Blocks are anonymous in the sheet - matched to people by order if possible.

        clear_assignments=True still reads the people and their salary/fringe rates,
        but records no grant assignments - giving an empty grid to fill in by hand.
        The spreadsheet itself is untouched."""
        ws = wb["Salaries & Fringe"]
        if clear_assignments:
            self.issue("error", "effort", "etl/effort_overrides.json",
                       "clear_sheet_assignments is TRUE - every salary assignment from the "
                       "'Salaries & Fringe' tab is being ignored, so committed salary reads $0 and the "
                       "runway is salary-free until you assign people. Set the flag back to false to restore.")
        starts = [r for r in range(1, ws.max_row + 1) if txt(ws.cell(r, 1).value) == "Year"]
        if not clear_assignments:
            self.issue("error", "people", "Salaries & Fringe",
                       f"{len(starts)} salary blocks carry no person name - identities are positional only")
        # existing named people, in config order, get the first blocks
        named = [row[0] for row in self.cx.execute(
            "SELECT id FROM people WHERE role IN ('grad','postdoc','staff','pi') "
            "AND status <> 'departed' ORDER BY id").fetchall()]
        pinned = getattr(self, "block_owner", {})
        named = [p for p in named if p not in pinned.values()]
        for bi, st in enumerate(starts):
            if st in getattr(self, "ignore_blocks", set()):
                self.issue("info", "people", f"Salaries & Fringe!row{st}",
                           "salary block skipped - it was deleted in the app "
                           "(listed under ignore_salary_blocks in etl/people.json)")
                continue
            rows = []
            r = st + 1
            while r <= ws.max_row and txt(ws.cell(r, 1).value) not in (None, "Year"):
                rows.append(r)
                r += 1
            if not rows:
                continue
            first_year, _ = clean_year(ws.cell(rows[0], 1).value)
            planned = (first_year or 0) >= 2027 and len(rows) <= 16 and bi >= 5
            if st in pinned:
                pid = pinned[st]
                self.issue("info", "people", f"Salaries & Fringe!row{st}",
                           f"salary block pinned to "
                           f"{self.cx.execute('SELECT display_name FROM people WHERE id=?',(pid,)).fetchone()[0]!r}")
                self.cx.execute("UPDATE people SET source_block_row=? WHERE id=?", (st, pid))
            elif named and not planned:
                pid = named.pop(0)
                self.cx.execute("UPDATE people SET source_block_row=? WHERE id=?", (st, pid))
                self.issue("warning", "people", f"Salaries & Fringe!row{st}",
                           f"block {bi+1} assigned to "
                           f"{self.cx.execute('SELECT display_name FROM people WHERE id=?',(pid,)).fetchone()[0]!r} "
                           f"by position only - VERIFY, then pin it with \"salary_block_row\": {st} in etl/people.json")
            else:
                label = f"Planned hire {bi + 1} (starts {first_year})"
                pid = self.cx.execute(
                    "INSERT INTO people(display_name,role,status,source_block_row) VALUES(?,?,?,?)",
                    (label, "tbh", "planned", st)).lastrowid
                self.issue("info", "people", f"Salaries & Fringe!row{st}",
                           f"unnamed salary block -> tracked as {label!r}; rename it in "
                           f"etl/people.json once you know who fills it")
            for r in rows:
                y, _ = clean_year(ws.cell(r, 1).value)
                sem = txt(ws.cell(r, 2).value)
                if y is None or sem not in SEMESTERS():
                    continue
                self.cx.execute("INSERT OR REPLACE INTO salary_profile"
                                "(person_id,cal_year,semester,salary,fringe,total) VALUES(?,?,?,?,?,?)",
                                (pid, y, sem, num(ws.cell(r, 3).value), num(ws.cell(r, 4).value),
                                 num(ws.cell(r, 5).value)))
                if clear_assignments:
                    continue
                for slot, (pms, pmsal, sf, code) in enumerate(((6, 7, 8, 9), (10, 11, 12, 13)), 1):
                    c = txt(ws.cell(r, code).value)
                    vals = (num(ws.cell(r, pms).value), num(ws.cell(r, pmsal).value), num(ws.cell(r, sf).value))
                    if not any(vals) and (not c or c == "N/A"):
                        continue
                    self.cx.execute("""INSERT INTO effort
                        (person_id,cal_year,semester,grant_id,grant_code_raw,pm_supplies,pm_salary,
                         salary_fringe,fund_slot,category,covers,source_row)
                        VALUES(?,?,?,?,?,?,?,?,?,?,?,?)""",
                        (pid, y, sem, self.grant(c, create_if_missing=False), c,
                         vals[0], vals[1], vals[2], slot, "Salaries & Fringe",
                         covers_of(vals[1], vals[0], vals[2]), r))
                    if (c and c != "N/A" and not self.grant_by_code.get(c)
                            and c not in getattr(self, "pool_codes", set())):
                        self.issue("info", "effort", f"Salaries & Fringe!row{r}",
                                   f"funding source {c!r} is neither a tracked grant nor a declared pool")
        # fellowship table, cols AB-AE
        for r in range(3, ws.max_row + 1):
            nm = txt(ws.cell(r, 28).value)
            if not nm:
                continue
            pid, raw = self.person(ws.cell(r, 31).value)
            y, _ = clean_year(ws.cell(r, 27).value)
            self.cx.execute("INSERT INTO fellowships(cal_year,name,amount,pm_support,person_id,awardee_raw)"
                            " VALUES(?,?,?,?,?,?)",
                            (y, nm, num(ws.cell(r, 29).value), num(ws.cell(r, 30).value), pid, raw))

    def load_summer_salary(self, wb, clear_assignments=False):
        """The second table on 'Salaries & Fringe' (cols O..Y): the PI's 9-month appointment
        with summer months bought off grants. One table, not per-person blocks, so it is
        attributed to the PI. These are ordinary salary rows - what makes them "summer"
        is the semester and the funding source, not a separate category."""
        ws = wb["Salaries & Fringe"]
        hrow = None
        for r in range(1, 12):
            if txt(ws.cell(r, 15).value) == "Year" and txt(ws.cell(r, 16).value) == "Semester":
                hrow = r
                break
        if hrow is None:
            self.issue("warning", "effort", "Salaries & Fringe",
                       "expected a summer-salary table at columns O..Y but found no header")
            return
        pi = self.cx.execute("SELECT id, display_name FROM people WHERE role='pi'").fetchone()
        if not pi:
            self.issue("error", "effort", "Salaries & Fringe!O",
                       "summer-salary table found but no person has role='pi' to attribute it to")
            return
        n = 0
        for r in range(hrow + 1, ws.max_row + 1):
            y, _ = clean_year(ws.cell(r, 15).value)
            sem = txt(ws.cell(r, 16).value)
            if y is None or sem not in SEMESTERS():
                if txt(ws.cell(r, 15).value) is None:
                    break
                continue
            self.cx.execute("INSERT OR REPLACE INTO salary_profile"
                            "(person_id,cal_year,semester,salary,fringe,total) VALUES(?,?,?,?,?,?)",
                            (pi[0], y, sem, num(ws.cell(r, 17).value), num(ws.cell(r, 18).value),
                             num(ws.cell(r, 19).value)))
            if clear_assignments:
                continue
            # Fund 1 at T/U/V (20,21,22), Fund 2 at W/X/Y (23,24,25)
            for slot, (pm, sf, code) in enumerate(((20, 21, 22), (23, 24, 25)), 1):
                c = txt(ws.cell(r, code).value)
                pmv, sfv = num(ws.cell(r, pm).value), num(ws.cell(r, sf).value)
                if not pmv and not sfv and (not c or c == "N/A"):
                    continue
                self.cx.execute("""INSERT INTO effort
                    (person_id,cal_year,semester,grant_id,grant_code_raw,pm_supplies,pm_salary,
                     salary_fringe,fund_slot,category,covers,source_row)
                    VALUES(?,?,?,?,?,?,?,?,?,?,?,?)""",
                    (pi[0], y, sem, self.grant(c, create_if_missing=False), c,
                     0, pmv, sfv, slot, "Salaries & Fringe", "salary", r))
                n += 1
                if (c and c != "N/A" and not self.grant_by_code.get(c)
                        and c not in getattr(self, "pool_codes", set())):
                    self.issue("info", "effort", f"Salaries & Fringe!row{r}",
                               f"summer salary charged to {c!r}, which is neither a tracked grant nor a pool")
        if n:
            self.issue("info", "effort", "Salaries & Fringe!O2",
                       f"loaded {n} PI summer-month assignment(s) for {pi[1]} from the second table "
                       f"on the Salaries & Fringe tab (columns O-Y)")
        elif clear_assignments:
            self.issue("info", "effort", "Salaries & Fringe!O2",
                       "summer-salary table found; assignments suppressed by clear_sheet_assignments")

    def load_travel_extra(self, path):
        """Trips logged in the app, added on top of whatever the spreadsheet holds."""
        if not os.path.exists(path):
            return
        cfg = json.load(open(path))
        n = 0
        for e in (cfg.get("entries") or []):
            key = txt(e.get("key"))
            if not key:
                continue
            sd, _ = as_date(e.get("start_date"))
            ed, _ = as_date(e.get("end_date"))
            y, _ = clean_year(e.get("cal_year"), sd)
            sem = txt(e.get("semester")) or semester_of(sd)
            parts = {k: float(e.get(k) or 0) for k in
                     ("airfare", "ground", "lodging", "registration", "food", "other")}
            total = float(e.get("total") or 0) or sum(parts.values())
            who = txt(e.get("traveller"))
            pid, _ = self.person(who) if who else (None, None)
            self.cx.execute("""INSERT INTO travel
                (trip,person_id,traveller_raw,location,start_date,end_date,cal_year,semester,
                 airfare,ground,lodging,registration,food,other,total,grant_id,source_row,
                 app_key,notes)
                VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,NULL,?,?)""",
                (txt(e.get("trip")) or "(untitled)", pid, who, txt(e.get("location")), sd, ed,
                 y, sem, parts["airfare"], parts["ground"], parts["lodging"],
                 parts["registration"], parts["food"], parts["other"], total,
                 self.grant(txt(e.get("grant_code"))), key, txt(e.get("notes"))))
            n += 1
        self.cx.commit()
        if n:
            self.issue("info", "travel", "etl/travel.json", f"loaded {n} trip(s) logged in the app")

    def load_equipment(self, wb):
        ws = wb["Equipment"]
        for r in range(2, ws.max_row + 1):
            item = txt(ws.cell(r, 1).value)
            if not item:
                continue
            qty, unit, total = num(ws.cell(r, 3).value), num(ws.cell(r, 4).value), num(ws.cell(r, 5).value)
            y, _ = clean_year(ws.cell(r, 7).value)
            if qty == 0 and unit:
                self.issue("info", "equipment", f"Equipment!row{r}",
                           f"{item}: quantity 0 at {unit:,.2f}/each - planned but not purchased?")
            self.cx.execute("""INSERT INTO transactions
                (item,vendor,quantity,unit_price,total,category,grant_id,cal_year,semester,source,source_row)
                VALUES(?,?,?,?,?,?,?,?,?,?,?)""",
                (item, txt(ws.cell(r, 2).value), qty, unit, total, self.category("Equipment"),
                 self.grant(txt(ws.cell(r, 6).value)), y, txt(ws.cell(r, 8).value), "Equipment", r))

    def load_equipment_items(self, wb, path):
        """The equipment register: one row per piece, plus its service contract.

        The sheet is the source of what was bought; etl/equipment.json owns everything the
        spreadsheet has no column for - the contract, its rate, and who pays it each year.
        """
        cfg = json.load(open(path)) if os.path.exists(path) else {}
        items = cfg.get("items") or {}
        removed = set(cfg.get("removed") or [])

        def slug(name):
            s = re.sub(r"[^a-z0-9]+", "-", (name or "").strip().lower()).strip("-")
            return s or "item"

        rowsin = []
        ws = wb["Equipment"]
        for r in range(2, ws.max_row + 1):
            item = txt(ws.cell(r, 1).value)
            if not item:
                continue
            y, _ = clean_year(ws.cell(r, 7).value)
            rowsin.append({"key": slug(item), "name": item, "vendor": txt(ws.cell(r, 2).value),
                           "quantity": num(ws.cell(r, 3).value), "unit_price": num(ws.cell(r, 4).value),
                           "price": num(ws.cell(r, 5).value), "purchase_year": y,
                           "purchase_semester": txt(ws.cell(r, 8).value),
                           "grant_code": txt(ws.cell(r, 6).value), "source_row": r, "added_in_app": 0})
        for e in (cfg.get("extra_items") or []):
            nm = txt(e.get("name"))
            if not nm:
                continue
            rowsin.append({"key": txt(e.get("key")) or slug(nm), "name": nm,
                           "vendor": txt(e.get("vendor")), "quantity": num(e.get("quantity")) or 1,
                           "unit_price": num(e.get("price")), "price": num(e.get("price")),
                           "purchase_year": e.get("purchase_year"),
                           "purchase_semester": txt(e.get("purchase_semester")),
                           "grant_code": txt(e.get("grant")) or txt(e.get("grant_code")),
                           "source_row": None, "added_in_app": 1})

        seen = {}
        for row in rowsin:
            if row["key"] in removed:
                continue
            k = row["key"]
            if k in seen:                      # two pieces with the same name: keep them apart
                n = 2
                while f"{k}-{n}" in seen:
                    n += 1
                k = f"{k}-{n}"
                row["key"] = k
            seen[k] = row

        for k, row in seen.items():
            o = items.get(k) or {}
            if "price" in o and o["price"] is not None:
                row["price"] = num(o["price"])
            if o.get("quantity") is not None:
                row["quantity"] = num(o["quantity"])
            if o.get("unit_price") is not None:
                row["unit_price"] = num(o["unit_price"])
            if o.get("purchase_year"):
                row["purchase_year"] = int(o["purchase_year"])
            if o.get("purchase_semester"):
                row["purchase_semester"] = txt(o["purchase_semester"])
            if o.get("grant"):
                row["grant_code"] = txt(o["grant"])
            sv = o.get("service") or {}
            on = 1 if sv.get("on") else 0
            pct = sv.get("pct")
            rate = num(sv.get("rate")) or 0.0
            if pct:
                rate = round((row["price"] or 0) * float(pct), 2)
            self.cx.execute("""INSERT INTO equipment
                (key,name,vendor,quantity,unit_price,price,purchase_year,purchase_semester,
                 grant_code,service_on,service_rate,service_pct,service_start,service_end,note,
                 source_row,added_in_app,origin)
                VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,
                       CASE WHEN ?=1 THEN 'app' ELSE 'sheet' END)""",
                (k, row["name"], row["vendor"], row["quantity"], row["unit_price"], row["price"],
                 row["purchase_year"], row["purchase_semester"], row["grant_code"],
                 on, rate, (float(pct) if pct else None),
                 (int(sv["start"]) if sv.get("start") else None),
                 (int(sv["end"]) if sv.get("end") else None),
                 txt(sv.get("note")), row["source_row"], row["added_in_app"],
                 row["added_in_app"]))
            eid = self.cx.execute("SELECT id FROM equipment WHERE key=?", (k,)).fetchone()[0]
            for fy, lst in (o.get("assignments") or {}).items():
                for a in (lst or []):
                    code = txt(a.get("grant"))
                    if not code:
                        continue
                    self.cx.execute("INSERT OR REPLACE INTO equipment_assignments"
                                    "(equipment_id,fiscal_year,grant_code,amount) VALUES(?,?,?,?)",
                                    (eid, int(fy), code, num(a.get("amount")) or 0.0))
        self.cx.commit()

    def load_equipment_from_orders(self, path):
        """Pick up equipment bought through the order log, so the register keeps itself current.

        The grants sheet's Equipment tab is hand-maintained and lags behind; the order log is
        where a purchase actually lands first. A line joins the register unless the register
        already knows that piece - matched on name, or on an identical price with a name that
        starts the same way, which is what a re-typed description looks like.
        """
        cfg = json.load(open(path)) if os.path.exists(path) else {}
        spec = cfg.get("import_from_orders") or {}
        srcs = spec.get("sources") or []
        cats = spec.get("categories") or []
        if not srcs or not cats:
            return
        removed = set(cfg.get("removed") or [])
        items = cfg.get("items") or {}
        filters = spec.get("category_filters") or {}

        def slug(name):
            s = re.sub(r"[^a-z0-9]+", "-", (name or "").strip().lower()).strip("-")
            return s or "item"

        def wanted(cat, name, price):
            """Some categories are mostly not equipment. 'Computers & Accessories' is a
            laptop now and then buried in mice, ink and adapters, so it carries a filter."""
            f = filters.get(cat)
            if not f:
                return True
            low = (name or "").lower()
            inc = [w for w in (f.get("include_any") or [])]
            exc = [w for w in (f.get("exclude_any") or [])]
            if inc and not any(w in low for w in inc):
                return False
            if any(w in low for w in exc):
                return False
            if f.get("min_price") and (price or 0) < float(f["min_price"]):
                return False
            return True

        have = {}
        for r in self.cx.execute("SELECT key, name, price, origin FROM equipment"):
            have[r[0]] = (r[1] or "", r[2] or 0.0, r[3] or "sheet")

        def already(name, price):
            """Same piece, or a second purchase of the same thing?

            The name alone is not enough: two lines can read 'Pipet-Lite Pipette Multi'
            and be two different pipettes at two different prices. The price has to
            match as well, otherwise a real purchase would vanish from the register.
            """
            k = slug(name)
            head = (name or "")[:12].strip().lower()
            words = {w for w in re.findall(r"[a-z]{5,}", (name or "").lower())}
            for k2, (nm, pr, org) in have.items():
                # never fold one order line into another: two laptops bought a month apart
                # carry the same description and the same price, and both are real
                if org == "orders":
                    continue
                if not price or abs((pr or 0) - price) >= 0.005:
                    continue
                if k2 == k or (head and nm[:12].strip().lower() == head):
                    return k2
                # the same price and a word in common: 'Bunsen Burners' on the sheet is the
                # 'Standard Bunsen Burners' on the order, just typed shorter
                if words & {w for w in re.findall(r"[a-z]{5,}", (nm or "").lower())}:
                    return k2
            if not price and k in have and have[k][2] != "orders":
                return k                     # nothing to compare on, so trust the name
            return None

        added = 0
        q = ("SELECT order_no, item, vendor, quantity, unit_price, total, date_ordered, cal_year, "
             "semester, grant_id, source_row, category FROM transactions WHERE ledger_role='canonical' "
             f"AND source IN ({','.join('?' for _ in srcs)}) "
             f"AND category IN ({','.join('?' for _ in cats)}) "
             "ORDER BY date_ordered, order_no")
        for row in self.cx.execute(q, list(srcs) + list(cats)).fetchall():
            (ono, item, vendor, qty, unit, total, dt, cy, sem, gid, srow, cat) = row
            if not item or not wanted(cat, item, total):
                continue
            k = slug(item)
            if k in removed:
                continue
            if already(item, total):
                continue
            base = k
            n = 2
            while k in have:
                k = f"{base}-{n}"
                n += 1
            code = None
            if gid:
                g = self.cx.execute("SELECT code FROM grants WHERE id=?", (gid,)).fetchone()
                code = g[0] if g else None
            o = items.get(k) or {}
            sv = o.get("service") or {}
            price = num(o["price"]) if o.get("price") is not None else (total or 0.0)
            rate = num(sv.get("rate")) or 0.0
            if sv.get("pct"):
                rate = round(price * float(sv["pct"]), 2)
            year = int(dt[:4]) if dt and len(dt) >= 4 and dt[:4].isdigit() else cy
            self.cx.execute("""INSERT INTO equipment
                (key,name,vendor,quantity,unit_price,price,purchase_year,purchase_semester,
                 grant_code,service_on,service_rate,service_pct,service_start,service_end,note,
                 source_row,added_in_app,origin,order_no,date_ordered)
                VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,0,'orders',?,?)""",
                (k, item, vendor, qty or 1, unit or total, price,
                 int(o["purchase_year"]) if o.get("purchase_year") else year,
                 sem, txt(o.get("grant")) or code,
                 1 if sv.get("on") else 0, rate, (float(sv["pct"]) if sv.get("pct") else None),
                 (int(sv["start"]) if sv.get("start") else None),
                 (int(sv["end"]) if sv.get("end") else None),
                 txt(sv.get("note")), srow, ono, dt))
            eid = self.cx.execute("SELECT id FROM equipment WHERE key=?", (k,)).fetchone()[0]
            for fy, lst in (o.get("assignments") or {}).items():
                for a in (lst or []):
                    if not a.get("grant"):
                        continue
                    self.cx.execute("INSERT OR REPLACE INTO equipment_assignments"
                                    "(equipment_id,fiscal_year,grant_code,amount) VALUES(?,?,?,?)",
                                    (eid, int(fy), a["grant"], num(a.get("amount")) or 0.0))
            have[k] = (item, price, "orders")
            added += 1
        if added:
            self.issue("info", "equipment", "New Orders",
                       f"{added} piece(s) of equipment picked up from the order log")
        self.equipment_from_orders = added
        self.cx.commit()

    def check_equipment(self):
        """A contract nobody pays for is the thing worth knowing about."""
        for r in self.cx.execute("""
                SELECT e.id, e.key, e.name, e.service_rate, e.service_start, e.service_end
                FROM equipment e WHERE e.service_on=1"""):
            eid, key, name, rate, s0, s1 = r
            if not rate:
                self.issue("warning", "equipment", key,
                           f"{name}: service contract is on but no annual rate is set")
                continue
            for (fy, got) in self.cx.execute(
                    "SELECT fiscal_year, SUM(amount) FROM equipment_assignments "
                    "WHERE equipment_id=? GROUP BY fiscal_year", (eid,)):
                if abs((got or 0) - rate) > 1:
                    self.issue("info", "equipment", f"{key} FY{str(fy)[2:]}",
                               f"{name}: FY{str(fy)[2:]} assigns ${got or 0:,.2f} against a "
                               f"${rate:,.2f} contract")
            for code, in self.cx.execute(
                    "SELECT DISTINCT grant_code FROM equipment_assignments WHERE equipment_id=?", (eid,)):
                if code not in self.grant_by_code:
                    self.issue("warning", "equipment", key,
                               f"{name}: service contract is charged to {code!r}, which is not a "
                               f"tracked grant")

    # ---- the administration's ledger
    def load_admin_statements(self, dirpath, cfg_path):
        """Expense-detail exports from the university's finance system.

        These come from the department's admin staff and are the institution's own
        record of what has been charged to a fund. They are loaded so they can be
        COMPARED with the lab's order log - never to feed a balance or a projection.
        Every statement in the folder is read; statements overlap in time, so charges
        are keyed and de-duplicated rather than appended.
        """
        cfg = json.load(open(cfg_path)) if os.path.exists(cfg_path) else {}
        cmap = dict(ADMIN_CATEGORY_MAP)
        cmap.update({k: v for k, v in (cfg.get("category_map") or {}).items()
                     if not k.startswith("_")})
        skip_files = set(cfg.get("ignore_files") or [])
        if not os.path.isdir(dirpath):
            return
        files = sorted(f for f in os.listdir(dirpath)
                       if f.lower().endswith((".xlsx", ".xlsm")) and not f.startswith("~$"))
        if not files:
            return
        seen_keys, unmapped = set(), {}
        for fn in files:
            if fn in skip_files:
                print(f"  admin statement  {fn} skipped (listed in etl/audit.json)")
                continue
            self._load_admin_file(os.path.join(dirpath, fn), fn, cmap, seen_keys, unmapped)
        for typ, n in sorted(unmapped.items(), key=lambda kv: -kv[1]):
            self.issue("warning", "admin ledger", typ,
                       f"{n} charge(s) use expenditure type {typ!r}, which is not mapped to one of "
                       f"the lab's categories - they are counted in the total but land in 'Other'. "
                       f"Add it to category_map in etl/audit.json.")
        self.cx.commit()

    def _load_admin_file(self, path, fn, cmap, seen_keys, unmapped):
        import hashlib
        sha = hashlib.sha256(open(path, "rb").read()).hexdigest()[:16]
        try:
            wb = openpyxl.load_workbook(path, data_only=True)
        except Exception as e:
            self.issue("error", "admin ledger", fn, f"could not be opened: {e}")
            return
        ws = self._admin_sheet(wb, fn)
        if ws is None:
            return
        hdr = {txt(c.value): i + 1 for i, c in enumerate(ws[1]) if txt(c.value)}
        missing = [k for k in ("Project Number", "Amount") if k not in hdr]
        if missing:
            self.issue("error", "admin ledger", f"{fn}!{ws.title}",
                       f"no {', '.join(missing)} column - is this an expense-detail export? "
                       f"Columns found: {sorted(hdr)[:12]}")
            return
        g = lambda r, k: ws.cell(r, hdr[k]).value if k in hdr else None

        fid = self.cx.execute(
            "INSERT INTO admin_files(filename,sha,imported_at,row_count,total) VALUES(?,?,?,0,0)",
            (fn, sha, dt.datetime.now().strftime("%Y-%m-%d %H:%M"))).lastrowid
        n = dup = 0
        total = 0.0
        dates, projects = [], set()
        for r in range(2, ws.max_row + 1):
            proj = txt(g(r, "Project Number"))
            # the export ends with a 'Grand Total' line that has no project number
            if not proj:
                continue
            amount = num(g(r, "Amount"))
            item_iso, derr = as_date(g(r, "Expenditure Item Date"))
            if derr:
                self.issue(derr[0], "admin ledger", f"{fn}!row{r}", derr[1])
            gl_iso, _ = as_date(g(r, "GL Accounting Date"))
            etype = txt(g(r, "Expenditure Type")) or ""
            ecat = txt(g(r, "Expenditure Category")) or ""
            txn = txt(g(r, "Transaction Number"))
            key = "|".join([proj, txn or f"row{r}", etype, item_iso or "", f"{amount:.2f}"])
            if key in seen_keys:
                dup += 1
                continue
            seen_keys.add(key)
            kind = "salary" if (ecat == "Salaries & Wages" or etype.startswith("S&W:")) else "nonsalary"
            cat = cmap.get(etype)
            if cat is None:
                unmapped[etype] = unmapped.get(etype, 0) + 1
                cat = "Salaries & Fringe" if kind == "salary" else "Other"
            pid, _ = self.person(self._admin_person(g(r, "Employee Name")))
            self.cx.execute("""INSERT INTO admin_charges
                (key,file_id,grant_id,project_number,txn_number,txn_source,exp_category,exp_type,
                 category,task,task_number,item_date,gl_date,employee_raw,person_id,supplier,
                 comment,amount,kind,source_row)
                VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                (key, fid, self.grant(proj), proj, txn, txt(g(r, "Transaction Source")),
                 ecat or None, etype or None, self.category(cat), txt(g(r, "Task")),
                 txt(g(r, "Task Number")), item_iso, gl_iso,
                 self._admin_default(g(r, "Employee Name")), pid,
                 self._admin_default(g(r, "Supplier")), txt(g(r, "Expenditure Comment")),
                 amount, kind, r))
            n += 1
            total += amount
            projects.add(proj)
            if item_iso:
                dates.append(item_iso)
        only = next(iter(projects)) if len(projects) == 1 else None
        self.cx.execute("""UPDATE admin_files SET row_count=?, total=?, min_date=?, max_date=?,
                           project_number=? WHERE id=?""",
                        (n, round(total, 2), min(dates) if dates else None,
                         max(dates) if dates else None, only, fid))
        if not n:
            self.issue("error", "admin ledger", fn, "no charge rows found in the statement")
            return
        print(f"  admin statement  {fn}: {n} charge(s), ${total:,.2f}, "
              f"{min(dates) if dates else '?'} to {max(dates) if dates else '?'}, "
              f"for {', '.join(sorted(projects)) or 'no project'}"
              + (f"  ({dup} already seen in another statement, not double-counted)" if dup else ""))

    @staticmethod
    def _admin_sheet(wb, fn):
        """The detail sheet. These exports pair a pivot table with the rows behind it;
        it is the rows we want, whatever the tab is called."""
        best = None
        for ws in wb.worksheets:
            head = {txt(c.value) for c in ws[1]} if ws.max_row else set()
            if "Project Number" in head and "Amount" in head:
                # prefer the one with the most rows - the pivot sheet can share headers
                if best is None or ws.max_row > best.max_row:
                    best = ws
        return best

    @staticmethod
    def _admin_default(v):
        """The finance system writes 'DEFAULT' where it means 'nothing'."""
        s = txt(v)
        return None if (s or "").upper() == "DEFAULT" else s

    @staticmethod
    def _admin_person(v):
        """'Lastname, Firstname' -> 'Firstname Lastname', so the alias table can resolve it."""
        s = txt(v)
        if not s or s.upper() == "DEFAULT":
            return None
        if "," in s:
            last, _, first = s.partition(",")
            return f"{first.strip()} {last.strip()}".strip()
        return s

    def mark_admin_reclasses(self):
        """A reclassification moves a charge from one account line to another as a
        +X and a -X on the same day. Both are real ledger entries and both must stay,
        but together they are worth nothing - so they are flagged, and every figure in
        the audit ignores them. A plain refund is NOT this: it has no matching partner,
        and it stays in as the real credit it is."""
        pat = re.compile(r"change expenditure type|reclass|cost transfer", re.I)
        groups, marked = {}, 0
        for cid, fid, proj, date, amount, comment in self.cx.execute(
                """SELECT id, file_id, project_number, item_date, amount, comment
                     FROM admin_charges WHERE amount <> 0 AND comment IS NOT NULL"""):
            if not pat.search(comment or ""):
                continue
            groups.setdefault((fid, proj, date, round(abs(amount), 2)), []).append((cid, amount))
        for group in groups.values():
            debits = [cid for cid, amt in group if amt > 0]
            credits = [cid for cid, amt in group if amt < 0]
            for a, b in zip(debits, credits):
                self.cx.execute("UPDATE admin_charges SET reclass=1 WHERE id IN (?,?)", (a, b))
                marked += 2
        if marked:
            print(f"  admin statement  {marked} reclassification row(s) net to zero "
                  f"(a charge moved between account lines); excluded from the audit")
        self.cx.commit()

    def check_admin_coverage(self):
        """Does the statement cover the same ground as the lab's own log? A statement
        that starts after the order log does is not evidence of unlogged spending."""
        for f in self.cx.execute("""SELECT filename, project_number, min_date, max_date, total
                                      FROM admin_files WHERE project_number IS NOT NULL"""):
            fn, proj, lo, hi, tot = f
            gid = self.grant_by_code.get(proj)
            if not gid:
                self.issue("warning", "admin ledger", fn,
                           f"the statement is for project {proj!r}, which is not a grant this tool "
                           f"tracks - its charges cannot be compared with anything")
                continue
            row = self.cx.execute(
                """SELECT MIN(date_ordered), MAX(date_ordered) FROM transactions
                    WHERE grant_id=? AND ledger_role='canonical' AND date_ordered IS NOT NULL""",
                (gid,)).fetchone()
            if not row or not row[0]:
                continue
            if lo and row[0] > lo:
                gap = self.cx.execute(
                    """SELECT COUNT(*), COALESCE(SUM(amount),0) FROM admin_charges
                        WHERE project_number=? AND reclass=0 AND kind='nonsalary'
                          AND item_date < ?""", (proj, row[0])).fetchone()
                if gap[0]:
                    print(f"  admin statement  {gap[0]} charge(s) (${gap[1]:,.2f}) on {proj} predate "
                          f"the lab's first logged order ({row[0]})")

    def load_extra_grants(self, path):
        """Grants created in the app. Loaded after the spreadsheet so a code clash is caught."""
        if not os.path.exists(path):
            return
        cfg = json.load(open(path))
        for g in (cfg.get("extra_grants") or []):
            code = txt(g.get("code"))
            if not code:
                continue
            if code in getattr(self, "ignore_grants", set()):
                continue
            if self.grant_by_code.get(code):
                self.issue("warning", "grants", code,
                           f"{code!r} is defined in the app but also comes from a spreadsheet tab; "
                           f"the spreadsheet version is kept")
                continue
            unit = "person_months" if g.get("unit") == "person_months" else "dollars"
            months = g.get("total_person_months")
            gid = self.cx.execute(
                """INSERT INTO grants(code,name,status,unit,starting_balance,
                                      total_person_months,covers_fringe,kind,
                                      start_date,end_date,source_sheet,notes)
                   VALUES(?,?,?,?,?,?,?,?,?,?,?,?)""",
                (code, g.get("name") or code, g.get("status") or "active", unit,
                 (float(g.get("starting_balance") or 0) or None) if unit == "dollars" else None,
                 (float(months) if unit == "person_months" and months not in (None, "") else None),
                 0 if g.get("covers_fringe") is False else 1,
                 g.get("kind") or None,
                 g.get("start_date") or None, g.get("end_date") or None,
                 "app", g.get("notes"))).lastrowid
            self.grant_by_code[code] = gid
            self.issue("info", "grants", code,
                       f"{g.get('name') or code} was created in the app, not read from a sheet")

    def load_grant_ignores(self, path):
        """Grants and tabs the user has removed from the tool."""
        self.ignore_grants, self.ignore_tabs = set(), set()
        if not os.path.exists(path):
            return
        cfg = json.load(open(path))
        self.ignore_grants = set(cfg.get("ignore_grants") or [])
        self.ignore_tabs = set(cfg.get("ignore_tabs") or [])
        for t in sorted(self.ignore_tabs):
            self.issue("info", "grants", t, "tab excluded from the tool (removed in the app)")
        for c in sorted(self.ignore_grants):
            self.issue("info", "grants", c, "grant excluded from the tool (removed in the app)")

    def apply_overrides(self, path):
        """Human corrections that must survive a re-import."""
        if not os.path.exists(path):
            return
        cfg = json.load(open(path))
        for code in (cfg.get("travel_not_allowed") or []):
            gid = self.grant_by_code.get(code)
            if gid:
                self.cx.execute("UPDATE grants SET travel_allowed=0 WHERE id=?", (gid,))
                self.issue("info", "travel", code, "this award does not permit travel")
        for code, per in (cfg.get("active_periods") or {}).items():
            if code.startswith("_"):
                continue
            gid = self.grant_by_code.get(code)
            if not gid:
                self.issue("warning", "config", "etl/grants.json",
                           f"active period set for {code!r}, which is not a tracked grant")
                continue
            self.cx.execute("UPDATE grants SET start_date=?, end_date=? WHERE id=?",
                            (per.get("start") or None, per.get("end") or None, gid))
        # What a source is measured in, and whether a month on it carries fringe. Applied
        # to any source whatever its origin, so an edit made in the app survives a rebuild
        # the same way a status or a name does.
        for code, e in (cfg.get("source_settings") or {}).items():
            if code.startswith("_"):
                continue
            gid = self.grant_by_code.get(code)
            if not gid:
                self.issue("warning", "config", "etl/grants.json",
                           f"unit settings for {code!r}, which is not a funding source the "
                           f"app knows about")
                continue
            if "unit" in e:
                unit = "person_months" if e["unit"] == "person_months" else "dollars"
                self.cx.execute("UPDATE grants SET unit=? WHERE id=?", (unit, gid))
                if unit == "person_months":
                    # a source cannot hold both a balance and a month allowance; the unit
                    # decides which one is real and the other is cleared rather than left
                    # behind to be picked up by something that does not check
                    self.cx.execute("UPDATE grants SET starting_balance=NULL WHERE id=?", (gid,))
            if "covers_fringe" in e:
                self.cx.execute("UPDATE grants SET covers_fringe=? WHERE id=?",
                                (0 if e["covers_fringe"] is False else 1, gid))
            if "total_person_months" in e:
                v = e["total_person_months"]
                self.cx.execute("UPDATE grants SET total_person_months=? WHERE id=?",
                                (None if v in (None, "") else float(v), gid))
        for code, o in cfg.get("status_overrides", {}).items():
            gid = self.grant_by_code.get(code)
            if not gid:
                self.issue("warning", "config", "etl/grants.json",
                           f"override for {code!r} but no such grant in the sheets")
                continue
            # COALESCE on status as well as name: an override may carry only a note, or
            # only a name, and a missing status means "leave it alone" - not NULL, which
            # the column rejects outright.
            self.cx.execute("UPDATE grants SET status=COALESCE(?,status), name=COALESCE(?,name), "
                            "notes=COALESCE(notes,'')||' | override: '||? WHERE id=?",
                            (o.get("status"), o.get("name"), o.get("note", ""), gid))
            # the "appears only on Main" error is resolved once a status is set
            self.cx.execute("DELETE FROM issues WHERE severity='error' AND area='grants' "
                            "AND detail LIKE ?", (f"%{o.get('name','').split(' (')[0]}%only on 'Main'%",))
        self.cx.commit()

    def apply_effort_overrides(self, path):
        """Effort assignments edited in the app. Applied last so they win over the sheets.

        Two shapes live in this file, and the difference between them is what the user
        actually said:

        `assignments` addresses one CELL - a single (person, semester) - and carries the
        FULL list of funding sources for it. An empty list clears the cell.

        `spans` addresses a RUN: one source, one person, an exact start and end date that
        may cross as many semesters as it likes. A run is expanded here into one effort
        row per semester it touches, each carrying the run's id, so it can be edited or
        removed later as the single thing it was entered as.

        Where the two meet, the CELL wins. That is what makes editing one semester of a
        run detach just that semester: the app writes a cell entry for it, and this skips
        the run's slice there while leaving the rest of the run alone.

        The older one-source-per-entry shape is still read. Several legacy entries for the
        same cell ACCUMULATE into that cell rather than overwriting each other.
        """
        if not os.path.exists(path):
            return
        cfg = json.load(open(path))
        cells = {}            # (pid, year, semester) -> list of sources
        order = []
        flags = {}            # (pid, year, semester) -> ignore_warning
        for o in cfg.get("assignments", []):
            row = self.cx.execute("SELECT id FROM people WHERE display_name=?",
                                  (o["person"],)).fetchone()
            if not row:
                self.issue("warning", "config", "etl/effort_overrides.json",
                           f"override for unknown person {o['person']!r}")
                continue
            k = (row[0], int(o["cal_year"]), o["semester"])
            if "ignore_warning" in o:
                flags[k] = bool(o["ignore_warning"])
            if k not in cells:
                cells[k] = []
                order.append(k)
            if "sources" in o:                 # authoritative: defines the whole cell
                cells[k] = list(o["sources"] or [])
            elif o.get("delete"):
                cells[k] = []
            else:                              # legacy single source: add to the cell
                cells[k].append({key: o.get(key) for key in
                                 ("grant_code", "category", "pm_salary",
                                  "pm_supplies", "salary_fringe")})
        n_cells = n_src = n_clear = 0
        for k in order:
            pid, year, sem = k
            self.cx.execute("DELETE FROM effort WHERE person_id=? AND cal_year=? AND semester=?",
                            (pid, year, sem))
            srcs = cells[k]
            if not srcs:
                n_clear += 1
                continue
            n_cells += 1
            for slot, sc in enumerate(srcs, 1):
                code = sc.get("grant_code") or None
                cov = sc.get("covers") or covers_of(float(sc.get("pm_salary") or 0),
                                                    float(sc.get("pm_supplies") or 0),
                                                    float(sc.get("salary_fringe") or 0))
                # Dates inside a single term are the precise statement of the same
                # assignment, so when they are present the months come FROM them rather
                # than from whatever was typed alongside.
                sd, ed = sc.get("start_date") or None, sc.get("end_date") or None
                if sd or ed:
                    mo = SPAN.months_for(year, sem, sd, ed)
                    pmsal = mo if cov != "supplies" else 0.0
                    pmsup = mo if cov != "salary" else 0.0
                else:
                    pmsal = float(sc.get("pm_salary") or 0)
                    pmsup = float(sc.get("pm_supplies") or 0)
                dol = float(sc.get("salary_fringe") or 0)
                if cov == "supplies":          # supplies-only funds carry no salary
                    pmsal, dol = 0.0, 0.0
                self.cx.execute(
                    """INSERT INTO effort(person_id,cal_year,semester,grant_id,grant_code_raw,
                       pm_supplies,pm_salary,salary_fringe,fund_slot,category,covers,
                       start_date,end_date,span_id,source_row)
                       VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,NULL,NULL)""",
                    (pid, year, sem, self.grant(code, create_if_missing=False), code,
                     pmsup, pmsal, dol, slot,
                     sc.get("category") or "Salaries & Fringe", cov, sd, ed))
                n_src += 1
        self.apply_effort_spans(cfg)
        for (pid, yy, sem), val in flags.items():
            self.cx.execute("INSERT OR REPLACE INTO cell_flags"
                            "(person_id,cal_year,semester,ignore_warning) VALUES(?,?,?,?)",
                            (pid, yy, sem, 1 if val else 0))
        n_ign = sum(1 for v in flags.values() if v)
        if n_ign:
            self.issue("info", "config", "etl/effort_overrides.json",
                       f"{n_ign} cell(s) have their month-total warning silenced on purpose")
        if n_cells or n_clear:
            self.issue("info", "config", "etl/effort_overrides.json",
                       f"applied {n_src} funding source(s) across {n_cells} cell(s) from the app, "
                       f"and cleared {n_clear} cell(s)")
        self.cx.commit()

    def apply_effort_spans(self, cfg):
        """Expand every `spans` entry into one effort row per semester it touches.

        A run is ADDITIVE to the cells it crosses: someone can be on their startup fund
        all year and pick up a second source in November without the second one wiping
        the first. The only thing a slice displaces is an earlier row for the SAME source
        in the same cell, which would otherwise be counted twice.

        A semester is skipped only when it has been explicitly detached from this run by
        being edited on its own - see write_effort in serve.py, which records that against
        the run. Merely already having an assignment is not enough, or laying a run over
        someone's existing funding would silently do nothing.

        Dollars are deliberately NOT set here; price_effort_spans does that once salaries
        are loaded, so a run re-prices itself when a salary changes instead of holding a
        figure that was true on the day it was entered.
        """
        entries = cfg.get("spans") or []
        if not entries:
            return
        n_span = n_slice = 0
        skipped = 0
        for sp in entries:
            row = self.cx.execute("SELECT id FROM people WHERE display_name=?",
                                  (sp.get("person"),)).fetchone()
            if not row:
                self.issue("warning", "config", "etl/effort_overrides.json",
                           f"funding run for unknown person {sp.get('person')!r}")
                continue
            pid = row[0]
            sid = sp.get("id") or None
            code = sp.get("grant_code") or None
            gid = self.grant(code, create_if_missing=False)
            if code and not gid:
                self.issue("warning", "config", "etl/effort_overrides.json",
                           f"funding run for {sp.get('person')!r} names {code!r}, which is not a "
                           f"known funding source - add it in the app or to etl/funding_sources.json")
            slices = SPAN.expand(sp.get("start_date"), sp.get("end_date"))
            if not slices:
                self.issue("warning", "config", "etl/effort_overrides.json",
                           f"funding run for {sp.get('person')!r} on {code or '?'} covers no term: "
                           f"{sp.get('start_date')!r} to {sp.get('end_date')!r}")
                continue
            cov = sp.get("covers") or "salary"
            cat = sp.get("category") or "Salaries & Fringe"
            # Semesters deliberately taken out of THIS run by editing them on their own.
            # Only these are skipped - a run is otherwise additive, so laying one over
            # someone's existing funding gives them both sources, not neither.
            detached = set(sp.get("detached") or [])
            n_span += 1
            for sl in slices:
                if f"{sl['cal_year']}-{sl['semester']}" in detached:
                    skipped += 1
                    continue
                self.cx.execute(
                    "DELETE FROM effort WHERE person_id=? AND cal_year=? AND semester=?"
                    "  AND (span_id=? OR (span_id IS NULL AND COALESCE(grant_code_raw,'')=?))",
                    (pid, sl["cal_year"], sl["semester"], sid, code or ""))
                slot = (self.cx.execute(
                    "SELECT COALESCE(MAX(fund_slot),0)+1 FROM effort "
                    "WHERE person_id=? AND cal_year=? AND semester=?",
                    (pid, sl["cal_year"], sl["semester"])).fetchone()[0])
                mo = sl["months"]
                self.cx.execute(
                    """INSERT INTO effort(person_id,cal_year,semester,grant_id,grant_code_raw,
                       pm_supplies,pm_salary,salary_fringe,fund_slot,category,covers,
                       start_date,end_date,span_id,source_row)
                       VALUES(?,?,?,?,?,?,?,0,?,?,?,?,?,?,NULL)""",
                    (pid, sl["cal_year"], sl["semester"], gid, code,
                     mo if cov != "salary" else 0.0,
                     mo if cov != "supplies" else 0.0,
                     slot, cat, cov, sl["start_date"], sl["end_date"], sid))
                n_slice += 1
        if n_span:
            note = (f"{n_span} funding run(s) expanded into {n_slice} semester slice(s)")
            if skipped:
                note += (f"; {skipped} semester(s) skipped because they were edited on their "
                         f"own and no longer follow their run")
            self.issue("info", "config", "etl/effort_overrides.json", note)
        self.cx.commit()

    def _monthly_rate_over(self, pid, fy, d0, d1, covers_fringe=True):
        """Monthly cost for a date range, weighted by the days each rate was in force."""
        periods = self.cx.execute(
            """SELECT effective_from, base_salary, tuition_amount, annual_cost
                 FROM v_person_rate WHERE person_id=? AND fiscal_year=?
                ORDER BY effective_from""", (pid, fy)).fetchall()
        if not periods:
            # Salary is entered only up to the current fiscal year. A later year is
            # projected by carrying the most recent rate forward - the same thing the
            # salary table shows - so a run reaching into next year is not half-priced.
            periods = self.cx.execute(
                """SELECT effective_from, base_salary, tuition_amount, annual_cost
                     FROM v_person_rate WHERE person_id=?
                    ORDER BY ABS(fiscal_year - ?), fiscal_year DESC, effective_from DESC
                    LIMIT 1""", (pid, fy)).fetchall()
        if not periods:
            return None

        def monthly(r):
            annual = r[3] if covers_fringe else (r[1] or 0) + (r[2] or 0)
            return (annual or 0) / 12.0

        if len(periods) == 1:
            return monthly(periods[0])
        fy0, fy1 = SPAN.fy_bounds(fy)
        d0, d1 = SPAN.parse_iso(d0) or fy0, SPAN.parse_iso(d1) or fy1
        starts = sorted((max(SPAN.parse_iso(r[0]) or fy0, fy0), r) for r in periods)
        total_days, weighted = 0, 0.0
        for i, (a, r) in enumerate(starts):
            b = starts[i + 1][0] - dt.timedelta(days=1) if i + 1 < len(starts) else fy1
            lo, hi = max(a, d0), min(b, d1)
            days = (hi - lo).days + 1
            if days <= 0:
                continue
            total_days += days
            weighted += monthly(r) * days
        return weighted / total_days if total_days else monthly(starts[0][1])

    def price_effort_spans(self):
        """Put dollars on the rows a run generated, at the person's rate for the term.

        Run after salaries load. Months are costed per FISCAL year, because a raise lands
        on 1 July and a summer term straddles it; a run that crosses the boundary is
        therefore charged at a blend of two rates rather than at whichever one happened
        to be current when it was entered.

        A source with covers_fringe = 0 pays base salary only. Tuition remission is left
        to the person's own switches, since it is a property of being a graduate student
        rather than of the fund paying them.
        """
        rows = self.cx.execute(
            """SELECT e.id, e.person_id, e.cal_year, e.semester, e.start_date, e.end_date,
                      e.covers, COALESCE(g.covers_fringe, 1)
               FROM effort e LEFT JOIN grants g ON g.id = e.grant_id
               WHERE e.span_id IS NOT NULL""").fetchall()
        if not rows:
            return
        priced = unpriced = 0
        for eid, pid, year, sem, sd, ed, cov, fringe in rows:
            if cov == "supplies":
                continue
            total = 0.0
            missing = False
            # Split by fiscal year, then by whatever rates ran during those particular
            # days. A year with one rate gives exactly the old figure; a year with a
            # raise in it charges each part at the rate that was actually in force.
            for fy, mo, d0, d1 in SPAN.fy_chunks(year, sem, sd, ed):
                rate = self._monthly_rate_over(pid, fy, d0, d1, fringe)
                if rate is None:
                    missing = True
                    continue
                total += rate * mo
            if missing and total == 0:
                unpriced += 1
                continue
            self.cx.execute("UPDATE effort SET salary_fringe=? WHERE id=?",
                            (round(total, 2), eid))
            priced += 1
        if unpriced:
            self.issue("warning", "effort", "funding runs",
                       f"{unpriced} run slice(s) carry no dollars because the person has no "
                       f"salary on file for that fiscal year - set one on the People tab")
        self.cx.commit()

    def reconcile(self):
        """Cross-workbook checks."""
        # General Expenses (grants wb) vs New Orders (orders wb) are duplicates
        a = self.cx.execute("SELECT COUNT(*),COALESCE(SUM(total),0) FROM transactions WHERE source='General Expenses'").fetchone()
        b = self.cx.execute("SELECT COUNT(*),COALESCE(SUM(total),0) FROM transactions WHERE source='New Orders'").fetchone()
        if a[0] and b[0]:
            same = a[0] == b[0] and abs(a[1] - b[1]) < 0.01
            tail = ("identical today, but nothing keeps them in sync"
                    if same else "ALREADY OUT OF SYNC")
            self.issue("error", "duplication", "General Expenses / New Orders",
                       f"the order log is duplicated across both workbooks: "
                       f"{a[0]} rows/${a[1]:,.2f} vs {b[0]} rows/${b[1]:,.2f} - {tail}")
        # vendor tabs: overlap with the main order log could not be established
        vd = self.cx.execute("SELECT COUNT(*),COALESCE(SUM(total),0) FROM transactions WHERE ledger_role='vendor_detail'").fetchone()
        if vd[0]:
            self.issue("error", "duplication", "vendor order tabs",
                       f"{vd[0]} vendor-tab rows (${vd[1]:,.2f}) may or may not also appear in the main order log. "
                       f"Matching by amount was inconclusive, so they are marked ledger_role='vendor_detail' and "
                       f"EXCLUDED from spend totals. Confirm whether vendor orders are entered in New Orders too.")
        # Do the hand-maintained per-grant rollups still agree with the detail they
        # are supposed to summarise? (order log + equipment + travel + salaries tabs)
        detail = {}
        for r in self.cx.execute("""SELECT g.code, t.cal_year, t.category, SUM(t.total) amt
                FROM transactions t JOIN grants g ON g.id=t.grant_id
                WHERE t.ledger_role='canonical' AND t.cal_year IS NOT NULL
                GROUP BY g.code, t.cal_year, t.category"""):
            detail[(r[0], r[1], r[2])] = detail.get((r[0], r[1], r[2]), 0) + r[3]
        for r in self.cx.execute("""SELECT g.code, tr.cal_year, SUM(tr.total) amt
                FROM travel tr JOIN grants g ON g.id=tr.grant_id
                WHERE tr.cal_year IS NOT NULL GROUP BY g.code, tr.cal_year"""):
            k = (r[0], r[1], "Travel")
            detail[k] = detail.get(k, 0) + r[2]
        has_effort = self.cx.execute("SELECT COUNT(*) FROM effort").fetchone()[0] > 0
        # grant tabs have a single "Salaries & Fringe" column, so summer salary rolls into it
        for r in self.cx.execute("""SELECT g.code, e.cal_year, SUM(e.salary_fringe) amt
                FROM effort e JOIN grants g ON g.id=e.grant_id GROUP BY g.code, e.cal_year"""):
            k = (r[0], r[1], "Salaries & Fringe")
            detail[k] = detail.get(k, 0) + r[2]
        sheet = {}
        for r in self.cx.execute("""SELECT g.code, ps.cal_year, ps.category, SUM(ps.amount) amt
                FROM planned_spend ps JOIN grant_years gy ON gy.id=ps.grant_year_id
                JOIN grants g ON g.id=gy.grant_id GROUP BY g.code, ps.cal_year, ps.category"""):
            sheet[(r[0], r[1], r[2])] = r[3]
        THRESH = 250.0
        gaps = []
        for k in set(sheet) | set(detail):
            if k[1] > 2026:          # future periods are projections, not actuals
                continue
            if k[2] == "Salaries & Fringe" and not has_effort:
                continue          # nothing to compare against while assignments are cleared
            sv, dv = sheet.get(k, 0.0), detail.get(k, 0.0)
            if abs(sv - dv) >= THRESH:
                gaps.append((abs(sv - dv), k, sv, dv))
        for _, k, sv, dv in sorted(gaps, reverse=True):
            self.issue("warning", "reconciliation", f"{k[0]} {k[1]} {k[2]}",
                       f"the grant tab says {sv:,.2f} but the underlying detail "
                       f"(orders/equipment/travel/salaries tabs) adds up to {dv:,.2f} "
                       f"- a {sv - dv:+,.2f} drift")
        if gaps:
            tot = sum(abs(s - d) for _, _, s, d in gaps)
            self.issue("error", "reconciliation", "per-grant tabs",
                       f"{len(gaps)} grant/year/category cells where the hand-maintained rollup disagrees "
                       f"with the detail by more than ${THRESH:,.0f} (${tot:,.0f} of drift in total). "
                       f"The rollups are typed by hand, so they drift as soon as a line item is added.")
        # rows whose Year/Semester columns disagree with their own date
        bad = list(self.cx.execute("""
            SELECT source, COUNT(*) n, ROUND(SUM(total),2) amt FROM transactions
            WHERE ledger_role='canonical' AND date_ordered IS NOT NULL AND cal_year IS NOT NULL
              AND cal_year <> CAST(substr(date_ordered,1,4) AS INTEGER)
            GROUP BY source ORDER BY amt DESC"""))
        for src, n, amt in bad:
            self.issue("error", "period tagging", src,
                       f"{n} line(s) totalling ${amt:,.2f} have a Year column that disagrees with "
                       f"their own order date. The date is used for period reporting; fix the Year "
                       f"column in the sheet so the two agree.")
        for r in self.cx.execute("""
                SELECT source, source_row, item, date_ordered, cal_year, semester, total
                FROM transactions
                WHERE ledger_role='canonical' AND date_ordered IS NOT NULL AND cal_year IS NOT NULL
                  AND cal_year <> CAST(substr(date_ordered,1,4) AS INTEGER)
                ORDER BY total DESC LIMIT 12"""):
            self.issue("warning", "period tagging", f"{r[0]}!row{r[1]}",
                       f"{str(r[2])[:44]!r} dated {r[3]} but tagged {r[5]} {r[4]}")
        # spending in a category that no grant tab ever budgets for
        for r in self.cx.execute("""SELECT t.category, COUNT(*) n, ROUND(SUM(t.total),2) amt,
                       COALESCE((SELECT per_person_month + per_year_flat FROM supply_rates sr
                                 WHERE sr.category = t.category), 0) rate
                FROM transactions t WHERE t.ledger_role='canonical' AND t.category IS NOT NULL
                  AND t.category NOT IN (SELECT DISTINCT category FROM budgets)
                GROUP BY t.category HAVING amt > 500 ORDER BY amt DESC"""):
            cat, n, amt, rate = r
            if rate:
                # no column on the grant tabs, but the tool projects it from a rate
                self.issue("info", "budget coverage", cat,
                           f"${amt:,.2f} across {n} line items is charged to {cat!r}. Your grant tabs "
                           f"have no column for it, so it never reaches their totals - the tool "
                           f"projects it from the Supplies tab instead.")
            else:
                self.issue("error", "budget coverage", cat,
                           f"${amt:,.2f} across {n} line items is charged to {cat!r}, but no grant tab "
                           f"has a budget column for it and it has no projection rate - this spending "
                           f"is invisible in every budget and every forecast")
        # grants with no spending at all
        for code, name in self.cx.execute("""
                SELECT g.code,g.name FROM grants g WHERE g.status='active'
                AND NOT EXISTS(SELECT 1 FROM transactions t WHERE t.grant_id=g.id)
                AND NOT EXISTS(SELECT 1 FROM travel tr WHERE tr.grant_id=g.id)"""):
            self.issue("info", "grants", code, f"{name}: no line-item spending recorded against it")
        self.cx.commit()


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--grants", default=os.path.join(ROOT, "data/raw/grants_snapshot.xlsx"))
    ap.add_argument("--orders", default=os.path.join(ROOT, "data/raw/orders_snapshot.xlsx"))
    # the database is per-machine and lives outside iCloud - see state_dir() in serve.py
    ap.add_argument("--db", default=(os.environ.get("GM_DB") or os.path.join(
        os.environ.get("GM_STATE") or os.path.expanduser(
            "~/Library/Application Support/GrantsManagement"), "grants.db")))
    ap.add_argument("--starter-orders", action="store_true",
                    help="write an empty orders workbook with the expected New Orders tab, "
                         "then exit")
    a = ap.parse_args()

    # A fresh install has examples but no live settings files yet. Create them before
    # anything tries to read one.
    SETTINGS.ensure_settings(verbose=True)

    if a.starter_orders:
        path, note = make_starter_orders(a.orders)
        print(f"  {note}")
        return

    L = Loader(a.db)
    L.load_issue_config(os.path.join(ROOT, "etl/issues.json"))
    L.load_people(os.path.join(ROOT, "etl/people.json"))
    L.load_person_month_sources(os.path.join(ROOT, "etl/funding_sources.json"))
    for c in CATEGORY_KIND:
        L.category(c)

    # Either workbook may be absent - a clone that has not been given any spreadsheets
    # yet, or a lab that keeps only one of them. Import what is there and say what is not,
    # rather than refusing to build a database at all.
    def workbook(path, label):
        if not os.path.exists(path):
            print(f"  no {label} workbook at {path} - skipping that half of the import")
            return None
        try:
            return openpyxl.load_workbook(path, data_only=True)
        except Exception as e:
            print(f"  could not read {path}: {e}")
            return None

    gwb = workbook(a.grants, "grants")
    owb = workbook(a.orders, "orders")

    L.load_grant_ignores(os.path.join(ROOT, "etl/grants.json"))
    if gwb is not None:
        for tab, (name, status) in grant_tabs().items():
            if tab in gwb.sheetnames and tab not in L.ignore_tabs:
                L.load_grant_tab(gwb, tab, name, status)
        L.load_main(gwb)
    L.load_extra_grants(os.path.join(ROOT, "etl/grants.json"))
    # after the grants exist, since a rate may be restricted to one of them
    L.load_supply_rates(os.path.join(ROOT, "etl/supply_rates.json"))
    L.load_grant_budgets(os.path.join(ROOT, "etl/grant_budgets.json"))
    # after the grants, since a PO says which fund it draws on
    L.load_blanket_pos(os.path.join(ROOT, "etl/blanket_pos.json"))
    if gwb is not None:
        L.load_transactions(gwb, "General Expenses", "General Expenses", ledger_role="mirror")
    if owb is not None:
        # One consolidated log, not New Orders plus a tab per vendor. See load_all_orders.
        L.load_all_orders(owb)
        L.check_all_orders(owb)
    if gwb is not None:
        L.load_travel(gwb, os.path.join(ROOT, "etl/travel.json"))
    L.load_travel_extra(os.path.join(ROOT, "etl/travel.json"))
    if gwb is not None:
        L.load_equipment(gwb)
        L.load_equipment_items(gwb, os.path.join(ROOT, "etl/equipment.json"))
    L.load_equipment_from_orders(os.path.join(ROOT, "etl/equipment.json"))
    eff_cfg_path = os.path.join(ROOT, "etl/effort_overrides.json")
    eff_cfg = json.load(open(eff_cfg_path)) if os.path.exists(eff_cfg_path) else {}
    _clear = bool(eff_cfg.get("clear_sheet_assignments"))
    if gwb is not None:
        L.load_effort(gwb, clear_assignments=_clear)
        L.load_summer_salary(gwb, clear_assignments=_clear)

    # The per-vendor tabs and the core-facilities tab are NOT loaded: every line on them
    # is already in `All Orders`, and reading both would count each order twice. The
    # vendor tabs are still opened by check_all_orders, to compare totals and nothing else.

    # the administration's own ledger, for comparison only - never counted anywhere
    L.load_admin_statements(os.path.join(ROOT, "data/raw/admin"),
                            os.path.join(ROOT, "etl/audit.json"))
    L.mark_admin_reclasses()

    L.apply_overrides(os.path.join(ROOT, "etl/grants.json"))
    L.apply_effort_overrides(os.path.join(ROOT, "etl/effort_overrides.json"))
    L.load_salaries(os.path.join(ROOT, "etl/salaries.json"))
    # after the salaries, so a run is costed at the rate for each fiscal year it crosses
    L.price_effort_spans()
    L.check_travel_permission()
    L.check_grant_budgets()
    L.check_grant_periods()
    L.check_supply_coverage()
    L.check_person_dates()
    L.drop_retired_categories()
    L.check_person_month_sources()
    L.check_blanket_pos()
    L.check_equipment()
    L.check_order_lines()
    L.check_admin_coverage()
    L.reconcile()

    # summary
    q = lambda s: L.cx.execute(s).fetchone()[0]
    print(f"  grants           {q('SELECT COUNT(*) FROM grants')}")
    print(f"  award periods    {q('SELECT COUNT(*) FROM grant_years')}")
    print(f"  people           {q('SELECT COUNT(*) FROM people')}")
    print(f"  transactions     {q('SELECT COUNT(*) FROM transactions')} rows")
    for role in ("canonical", "encumbrance", "mirror"):
        print(f"     {role:14} {q(f'SELECT COUNT(*) FROM transactions WHERE ledger_role={role!r}'):>5} rows  "
              f"${q(f'SELECT COALESCE(SUM(total),0) FROM transactions WHERE ledger_role={role!r}'):>12,.2f}")
    print(f"  travel records   {q('SELECT COUNT(*) FROM travel')}"
          f"  ({q('SELECT COUNT(*) FROM travel WHERE app_key IS NOT NULL')} logged in the app)")
    print(f"  effort rows      {q('SELECT COUNT(*) FROM effort')}")
    print(f"  funding sources  {q('SELECT COUNT(*) FROM grants')}"
          f"  ({q('SELECT COUNT(*) FROM grants WHERE unit="person_months"')} in person-months)")
    print(f"  funding runs     {q('SELECT COUNT(DISTINCT span_id) FROM effort WHERE span_id IS NOT NULL')}"
          f"  ({q('SELECT COUNT(*) FROM effort WHERE span_id IS NOT NULL')} semester slices)")
    print(f"  blanket POs      {q('SELECT COUNT(*) FROM blanket_pos')}")
    print(f"  supply rates     {q('SELECT COUNT(*) FROM supply_rates')}")
    print(f"  year budgets     {q('SELECT COUNT(*) FROM grant_budgets')}")
    print(f"  salary rows      {q('SELECT COUNT(*) FROM person_salary')}")
    na = q("SELECT COUNT(*) FROM admin_charges")
    if na:
        print(f"  admin charges    {na} rows  "
              f"${q('SELECT COALESCE(SUM(amount),0) FROM admin_charges WHERE reclass=0'):,.2f}  "
              f"(from {q('SELECT COUNT(*) FROM admin_files')} statement file(s))")
    print(f"  budget lines     {q('SELECT COUNT(*) FROM budgets')}")
    print(f"  planned spend    {q('SELECT COUNT(*) FROM planned_spend')}")
    for sev in ("error", "warning", "info"):
        print(f"  issues [{sev}]  {q(f'SELECT COUNT(*) FROM issues WHERE severity={sev!r}')}")
    print(f"\n  -> {a.db}")


if __name__ == "__main__":
    main()
