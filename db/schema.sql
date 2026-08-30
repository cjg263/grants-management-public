-- Lab grants management — normalized schema
-- Replaces 33 spreadsheet tabs across 2 Google Sheets workbooks.
PRAGMA foreign_keys = ON;

DROP VIEW  IF EXISTS v_admin_by_category;
DROP VIEW  IF EXISTS v_person_rate;
DROP VIEW  IF EXISTS v_person_cost;
DROP VIEW  IF EXISTS v_pool_usage;
DROP VIEW  IF EXISTS v_grant_burn;
DROP VIEW  IF EXISTS v_person_effort;
DROP VIEW  IF EXISTS v_actuals_by_grant_period;
DROP TABLE IF EXISTS issues;
DROP TABLE IF EXISTS admin_charges;
DROP TABLE IF EXISTS admin_files;
DROP TABLE IF EXISTS supply_rates;
DROP TABLE IF EXISTS po_increases;
DROP TABLE IF EXISTS blanket_pos;
DROP TABLE IF EXISTS cell_flags;
DROP TABLE IF EXISTS grant_budgets;
DROP TABLE IF EXISTS effort;
DROP TABLE IF EXISTS person_salary_fy;
DROP TABLE IF EXISTS person_salary;
DROP TABLE IF EXISTS salary_profile;
DROP TABLE IF EXISTS fellowships;
DROP TABLE IF EXISTS travel;
DROP TABLE IF EXISTS transactions;
DROP TABLE IF EXISTS planned_spend;
DROP TABLE IF EXISTS budgets;
DROP TABLE IF EXISTS grant_years;
DROP TABLE IF EXISTS grants;
DROP TABLE IF EXISTS people;
DROP TABLE IF EXISTS categories;
DROP TABLE IF EXISTS db_build;

-- ---------- what this copy was built from ----------
--
-- The database is derived data: it is rebuilt from the .xlsx snapshots plus etl/*.json,
-- and each machine keeps its own copy outside iCloud so two machines never write to one
-- synced file. The cost of that is a schema change being easy to miss - `git pull` brings
-- a new table, this machine's database is still the old shape, and the first sign of it
-- is a tab that will not draw ("no such table: ...").
--
-- So the build stamps the fingerprint of THIS FILE here, and serve.py compares it against
-- the file on disk at launch. When they differ the database predates the schema and is
-- rebuilt before anything is served, which turns that failure into a pause at startup.
CREATE TABLE db_build (
  id           INTEGER PRIMARY KEY CHECK (id = 1),  -- one row, ever
  schema_hash  TEXT,      -- of db/schema.sql, as etl/settings.py:schema_hash() computes it
  built_at     TEXT       -- ISO timestamp, so `built_at` answers "how old is this copy?"
);

-- ---------- reference ----------
CREATE TABLE categories (
  name        TEXT PRIMARY KEY,
  kind        TEXT NOT NULL DEFAULT 'supplies',  -- personnel | supplies | travel | equipment | other
  sort_order  INTEGER
);

CREATE TABLE people (
  id           INTEGER PRIMARY KEY,
  display_name TEXT NOT NULL UNIQUE,
  netid        TEXT UNIQUE,
  role         TEXT,          -- pi | grad | postdoc | staff | rotation | tbh (to be hired)
  status       TEXT DEFAULT 'active',   -- active | departed | planned
  start_date   TEXT,          -- ISO date they joined (or are expected to)
  end_date     TEXT,          -- ISO date they are expected to leave; NULL = open-ended
  -- header row of the 'Salaries & Fringe' block this person owns, when they came from one.
  -- Needed so removing them can suppress that block instead of leaving it to be
  -- re-assigned to somebody else on the next import.
  source_block_row INTEGER,
  notes        TEXT
);

-- every string that has ever referred to this person in the spreadsheets
CREATE TABLE person_aliases (
  alias     TEXT PRIMARY KEY,
  person_id INTEGER REFERENCES people(id),
  confident INTEGER NOT NULL DEFAULT 1   -- 0 = guessed, needs human confirmation
);

-- ---------- grants ----------
-- Every funding source the lab draws on, in one table: grants you hold AND the support
-- you don't (departmental commitments, teaching, training grants, fellowships). They
-- were separate tables once, which meant two dropdowns, two editors and two ways to ask
-- the same question. What actually differs between them is the UNIT they are awarded in,
-- so that is what the row records.
CREATE TABLE grants (
  id               INTEGER PRIMARY KEY,
  code             TEXT NOT NULL UNIQUE,  -- the "Project Number" used across sheets
  name             TEXT NOT NULL,
  sponsor          TEXT,
  status           TEXT NOT NULL DEFAULT 'active',  -- active | pending | closed
  -- What this source is measured in, and therefore what it can run out of:
  --   dollars       = an award with a balance. Orders, travel and salary all draw it down.
  --   person_months = support awarded as time, not money (a T32 slot, five committed
  --                   summer months). Salary draws it down in MONTHS; it holds no balance,
  --                   so it can never be charged for an order and never enters a dollar runway.
  unit             TEXT NOT NULL DEFAULT 'dollars'
                   CHECK (unit IN ('dollars','person_months')),
  starting_balance REAL,                  -- the award, when unit='dollars'
  total_person_months REAL,               -- the award, when unit='person_months'. NULL = uncapped
  -- Whether a person-month charged here carries fringe on top of base salary, or base
  -- alone. A stipend-only training grant pays no fringe, and costing one as though it
  -- did overstates what the source is carrying by a third.
  covers_fringe    INTEGER NOT NULL DEFAULT 1,
  -- finer description, mostly for person-month sources:
  -- summer_salary | student_support | training_grant | fellowship | teaching
  kind             TEXT,
  start_date       TEXT,
  end_date         TEXT,
  indirect_rate    REAL,
  -- some awards do not permit travel at all
  travel_allowed   INTEGER NOT NULL DEFAULT 1,
  source_sheet     TEXT,
  notes            TEXT
);

-- an award year = one budget period, made of 3 semesters (Spring/Summer/Fall blocks in the sheets)
CREATE TABLE grant_years (
  id         INTEGER PRIMARY KEY,
  grant_id   INTEGER NOT NULL REFERENCES grants(id),
  period_no  INTEGER NOT NULL,     -- 1,2,3... in sheet order
  label      TEXT,                 -- e.g. "2026-27"
  UNIQUE(grant_id, period_no)
);

CREATE TABLE budgets (
  id            INTEGER PRIMARY KEY,
  grant_year_id INTEGER NOT NULL REFERENCES grant_years(id),
  category      TEXT NOT NULL REFERENCES categories(name),
  amount        REAL NOT NULL DEFAULT 0,
  UNIQUE(grant_year_id, category)
);

-- what the per-grant tab records as spend for a (year, semester, category).
-- Kept separate from `transactions` because the sheets hold semester rollups
-- that don't always reconcile to line items.
CREATE TABLE planned_spend (
  id            INTEGER PRIMARY KEY,
  grant_year_id INTEGER NOT NULL REFERENCES grant_years(id),
  cal_year      INTEGER NOT NULL,
  semester      TEXT NOT NULL,       -- Spring | Summer | Fall
  category      TEXT NOT NULL REFERENCES categories(name),
  amount        REAL NOT NULL DEFAULT 0,
  UNIQUE(grant_year_id, cal_year, semester, category)
);

-- ---------- actual line items ----------
CREATE TABLE transactions (
  id           INTEGER PRIMARY KEY,
  order_no     INTEGER,
  -- The order number as the source wrote it. New Orders numbers its own rows, but a
  -- vendor's reference ("Q-712692", "8LS45H") is not a number, and `order_no` cannot hold
  -- one. Kept so a line can still be looked up with the vendor.
  order_ref    TEXT,
  item         TEXT,
  person_id    INTEGER REFERENCES people(id),
  vendor       TEXT,
  catalog_no   TEXT,
  link         TEXT,
  quantity     REAL,
  unit_price   REAL,
  fees         REAL DEFAULT 0,
  total        REAL,
  category     TEXT REFERENCES categories(name),   -- the lab's budget category
  vendor_category TEXT,                              -- the vendor's own product label, if any
  grant_id     INTEGER REFERENCES grants(id),
  date_ordered TEXT,
  date_received TEXT,
  po_number    TEXT,
  cal_year      INTEGER,
  semester     TEXT,
  source       TEXT NOT NULL,       -- which sheet/tab it came from
  -- Which log the consolidated tab drew a row from - "New Orders", "Twist", "Core
  -- Facility". `source` says which tab the app read; this says where the sheet got it.
  origin       TEXT,
  status       TEXT,                -- the sheet's own: Received | Outstanding | ...
  source_row   INTEGER,
  -- how this row should be treated when summing spend:
  --   canonical     = count it
  --   encumbrance   = a line that PUTS money on a blanket PO rather than spending it.
  --                   Counting it as well as the orders drawn against that PO would be
  --                   the same money twice, so it is left out of every spend total and
  --                   read only by the PO arithmetic, which needs the ceiling.
  --   mirror        = exact duplicate of a canonical row in the other workbook; never count
  --   vendor_detail = no longer produced. The per-vendor tabs used to be imported beside
  --                   the main order log with their overlap unverified; the sheet now
  --                   consolidates both into `All Orders`, which is read instead.
  ledger_role  TEXT NOT NULL DEFAULT 'canonical'
);
CREATE INDEX idx_tx_grant ON transactions(grant_id);
CREATE INDEX idx_tx_period ON transactions(cal_year, semester);
CREATE INDEX idx_tx_person ON transactions(person_id);

CREATE TABLE travel (
  id            INTEGER PRIMARY KEY,
  trip          TEXT,
  person_id     INTEGER REFERENCES people(id),
  traveller_raw TEXT,
  location      TEXT,
  start_date    TEXT,
  end_date      TEXT,
  cal_year      INTEGER,
  semester      TEXT,
  airfare       REAL DEFAULT 0,
  ground        REAL DEFAULT 0,
  lodging       REAL DEFAULT 0,
  registration  REAL DEFAULT 0,
  food          REAL DEFAULT 0,
  other         REAL DEFAULT 0,
  total         REAL,
  grant_id      INTEGER REFERENCES grants(id),
  source_row    INTEGER,
  -- set when the entry was logged in the app rather than read off the spreadsheet;
  -- only app entries can be edited or deleted here
  app_key       TEXT,
  notes         TEXT
);

-- ---------- people on grants ----------
-- one row per (person, semester, salary source). This is the table that answers
-- "who is paid from what" and drives salary projections.
CREATE TABLE effort (
  id           INTEGER PRIMARY KEY,
  person_id    INTEGER NOT NULL REFERENCES people(id),
  cal_year     INTEGER NOT NULL,
  semester     TEXT NOT NULL,
  grant_id     INTEGER REFERENCES grants(id),
  grant_code_raw TEXT,               -- kept when the code isn't a known grant (T32, Student Support, ...)
  pm_salary    REAL DEFAULT 0,       -- person-months charged for salary
  pm_supplies  REAL DEFAULT 0,       -- person-months used to scale supply budgets
  salary_fringe REAL DEFAULT 0,      -- $ charged to this grant
  fund_slot    INTEGER NOT NULL,     -- 1 or 2 (the sheet's two-fund split)
  -- which kind of salary this is. Academic-year salary for students/postdocs is
  -- 'Salaries & Fringe'; PI summer months bought off a grant are 'Summer Salary'.
  category     TEXT NOT NULL DEFAULT 'Salaries & Fringe' REFERENCES categories(name),
  -- what this fund actually covers for this person in this semester:
  --   salary   = pays their salary only
  --   supplies = covers their share of supply/consumable budget only, no salary
  --   both     = pays salary AND carries their supply allocation
  covers       TEXT NOT NULL DEFAULT 'salary'
               CHECK (covers IN ('salary','supplies','both')),
  -- The exact dates this row covers INSIDE its semester. NULL means the whole term.
  -- A semester is the grain everything else works in - the sheets, the runway, the
  -- fiscal-year salary blend - so a date range is not a competing way to store an
  -- assignment. It is a more precise statement of the same one, and the months follow
  -- from it rather than being typed in and hoped for.
  start_date   TEXT,
  end_date     TEXT,
  -- Set when this row is one semester's slice of a single assignment the user made
  -- across a longer date range ("on that grant from 1 Nov to next August"). Every slice of
  -- that run carries the same span_id, which is what lets the run be edited or removed
  -- as the one thing it was entered as. NULL = a plain single-semester assignment.
  span_id      TEXT,
  source_row   INTEGER
);
CREATE INDEX idx_effort_span ON effort(span_id);
CREATE INDEX idx_effort_person ON effort(person_id, cal_year, semester);
CREATE INDEX idx_effort_grant ON effort(grant_id);

CREATE TABLE salary_profile (
  id         INTEGER PRIMARY KEY,
  person_id  INTEGER NOT NULL REFERENCES people(id),
  cal_year   INTEGER NOT NULL,
  semester   TEXT NOT NULL,
  salary     REAL,
  fringe     REAL,
  total      REAL,
  UNIQUE(person_id, cal_year, semester)
);

-- What a person costs, per year. This is the editable source of truth, seeded from the
-- spreadsheet on first import and thereafter maintained in etl/salaries.json.
-- salary_profile (below/above) keeps the raw observed sheet values for comparison.
-- What a person costs, from a DATE. A row says "this is the rate from here until the
-- next row", so a raise that lands mid-year is expressible instead of having to be
-- rounded to the fiscal-year boundary.
--
-- `effective_from` defaults to the first day of its fiscal year, which is where every
-- rate used to start and what makes a year with no mid-year change identical to what it
-- was before. `fiscal_year` is kept alongside it because that is still how salary is
-- entered and displayed - the date is the precision, the year is the organising unit.
CREATE TABLE person_salary (
  id            INTEGER PRIMARY KEY,
  person_id     INTEGER NOT NULL REFERENCES people(id),
  -- FISCAL year, per etl/calendar.json. By default 1 July to 30 June, named for the year
  -- it ends: FY2027 = Jul 2026 - Jun 2027 = Summer 2026 + Fall 2026 + Spring 2027.
  fiscal_year   INTEGER NOT NULL,
  -- ISO date this rate takes effect. NEVER null: a rate with no start could not be
  -- ordered against the others, and ordering is the whole point of the table.
  effective_from TEXT NOT NULL,
  base_salary   REAL NOT NULL DEFAULT 0,
  fringe_rate   REAL NOT NULL DEFAULT 0,   -- fraction of base, e.g. 0.385
  apply_fringe  INTEGER NOT NULL DEFAULT 1,
  -- tuition is a RATE on base salary, like fringe (grad tuition remission is charged
  -- as a percentage of stipend, not a flat sum)
  tuition_rate  REAL NOT NULL DEFAULT 0,
  apply_tuition INTEGER NOT NULL DEFAULT 0,
  notes         TEXT,
  UNIQUE(person_id, effective_from)
);
CREATE INDEX idx_salary_person_fy ON person_salary(person_id, fiscal_year);

-- One row per person per fiscal year, holding the DAY-WEIGHTED average of whatever rates
-- were in force across that year. Derived from person_salary on import, never edited.
--
-- It exists so that everything which asks "what does this person cost in FY27" keeps
-- getting one answer and one row, exactly as it did when a year could only hold a single
-- rate. Without it, a mid-year raise would silently turn every such lookup into two rows
-- and whichever came first would win.
CREATE TABLE person_salary_fy (
  person_id     INTEGER NOT NULL REFERENCES people(id),
  fiscal_year   INTEGER NOT NULL,
  base_salary   REAL NOT NULL DEFAULT 0,
  fringe_rate   REAL NOT NULL DEFAULT 0,
  apply_fringe  INTEGER NOT NULL DEFAULT 1,
  tuition_rate  REAL NOT NULL DEFAULT 0,
  apply_tuition INTEGER NOT NULL DEFAULT 0,
  -- how many distinct rates ran during the year: 1 is the ordinary case, more means the
  -- figures above are a blend and the year should say so wherever it is shown
  rate_periods  INTEGER NOT NULL DEFAULT 1,
  notes         TEXT,
  PRIMARY KEY (person_id, fiscal_year)
);

CREATE TABLE fellowships (
  id         INTEGER PRIMARY KEY,
  cal_year   INTEGER,
  name       TEXT,
  amount     REAL,
  pm_support REAL,
  person_id  INTEGER REFERENCES people(id),
  awardee_raw TEXT
);

-- Expected non-salary spend per person-month of supply support, by category.
-- Verified against the source spreadsheet: budget / person-months reproduces each rate.
CREATE TABLE supply_rates (
  category         TEXT PRIMARY KEY REFERENCES categories(name),
  per_person_month REAL NOT NULL DEFAULT 0,
  per_year_flat    REAL NOT NULL DEFAULT 0,
  -- Some costs are only ever borne by one fund - lab software and computing come out of
  -- the startup fund, not out of project grants. NULL means any grant may carry it.
  restricted_to    TEXT REFERENCES grants(code),
  -- What the person-months driver is:
  --   'grant' = the supply months assigned to the grant being projected
  --   'lab'   = the supply months across the whole lab. A lab-wide cost such as software
  --             scales with everyone's activity even though one fund pays for it.
  scope            TEXT NOT NULL DEFAULT 'grant' CHECK (scope IN ('grant','lab'))
);

-- Per-cell overrides on the People grid. Currently just "stop telling me the months
-- in this cell do not add up", which is a legitimate answer for a deliberate part-term.
-- Capital equipment, and the service contracts that follow it. The purchase itself is a
-- transaction like any other; this table is about the ONGOING cost, which no order line
-- records until it is invoiced.
CREATE TABLE equipment (
  id            INTEGER PRIMARY KEY,
  key           TEXT UNIQUE NOT NULL,   -- stable slug, survives a re-import
  name          TEXT NOT NULL,
  vendor        TEXT,
  quantity      REAL,
  unit_price    REAL,
  price         REAL,                   -- what was actually paid
  purchase_year INTEGER,
  purchase_semester TEXT,
  grant_code    TEXT,                   -- what paid for the purchase
  service_on    INTEGER NOT NULL DEFAULT 0,
  service_rate  REAL NOT NULL DEFAULT 0,  -- $ per year, or derived from service_pct
  service_pct   REAL,                     -- annual cost as a fraction of price, if set that way
  service_start INTEGER,                 -- first fiscal year the contract runs
  service_end   INTEGER,                 -- last fiscal year, NULL = open-ended
  note          TEXT,
  source_row    INTEGER,
  added_in_app  INTEGER NOT NULL DEFAULT 0,
  origin        TEXT,          -- 'sheet' | 'orders' | 'app': where the register learned of it
  order_no      INTEGER,       -- set when it arrived through the order log
  date_ordered  TEXT
);

-- Which grant pays a contract in a given fiscal year. One row per grant per year, so a
-- year can be split across funds the way a person's salary can.
CREATE TABLE equipment_assignments (
  equipment_id INTEGER NOT NULL REFERENCES equipment(id),
  fiscal_year  INTEGER NOT NULL,
  grant_code   TEXT    NOT NULL,
  amount       REAL    NOT NULL DEFAULT 0,
  PRIMARY KEY (equipment_id, fiscal_year, grant_code)
);
CREATE INDEX idx_eqa_year ON equipment_assignments(fiscal_year);

-- A blanket purchase order: an arrangement with one vendor to charge the lab's account up
-- to an agreed ceiling, drawn down over months rather than spent in one order.
--
-- Two figures matter and they come from different places, which is the whole reason this
-- table exists rather than being derived on the fly:
--
--   AUTHORISED is the ceiling, and it is an ENCUMBRANCE: the order log records setting a
--     PO up and topping it up as lines in the `Purchase Order` category carrying the PO
--     number, so it is the sum of those lines unless a figure is entered here instead.
--     Money added to the PO that never reached the order log is recorded in
--     `po_increases` and added on top; see that table.
--   CHARGED is what has been drawn against it: every OTHER line carrying the number,
--     across New Orders and the vendor tabs. A real figure, not a guess.
--   The university's statements do NOT carry a PO number, so matching them by supplier
--     and date is now only a CROSS-CHECK against the order log - it no longer feeds
--     CHARGED. That comparison is honest but approximate, and
--     `charged_override` is how a real figure from the vendor or the finance office
--     replaces it.
CREATE TABLE blanket_pos (
  id            INTEGER PRIMARY KEY,
  po_number     TEXT NOT NULL UNIQUE,   -- matches transactions.po_number
  vendor        TEXT,
  grant_code    TEXT,                   -- the fund it draws on
  opened        TEXT,                   -- ISO date it was set up
  expires       TEXT,                   -- ISO date it lapses; NULL = open-ended
  -- set to override what the order log says the ceiling is
  limit_override   REAL,
  -- set to override the estimate from the statements
  charged_override REAL,
  status        TEXT NOT NULL DEFAULT 'open' CHECK (status IN ('open','closed')),
  -- Which budget the money still on this PO belongs against. The app can usually work it
  -- out from what has already been drawn - a Twist PO draws DNA synthesis - but a PO with
  -- nothing drawn yet has nothing to infer from, and one vendor can straddle two
  -- categories. Set here, it wins over what the draws imply.
  category      TEXT REFERENCES categories(name),
  notes         TEXT,
  source        TEXT                    -- 'app' | 'orders': how the app learned of it
);
CREATE INDEX idx_po_number ON blanket_pos(po_number);

-- Money added to a blanket PO after it was set up.
--
-- Normally a top-up reaches the app on its own: purchasing raises the ceiling, an order
-- line carrying the PO number appears in the log, and the sum goes up. This table is for
-- when it does not - the ceiling is raised by a phone call or an email and nothing lands
-- in the order log. Each row is one such addition, and it is ADDED to the base ceiling
-- (the order log's sum, or `blanket_pos.limit_override` when one is set) rather than
-- replacing it.
--
-- The risk this table carries is double counting: an increase entered here that later
-- shows up in the order log too would be counted twice. Nothing can detect that with
-- certainty, so the app looks for order lines of the same amount near the same date and
-- says so, rather than silently picking one.
CREATE TABLE po_increases (
  po_number  TEXT NOT NULL,        -- matches blanket_pos.po_number
  seq        INTEGER NOT NULL,     -- stable within a PO; how one is edited or removed
  dated      TEXT,                 -- ISO date the money was added; NULL = undated
  amount     REAL NOT NULL,
  note       TEXT,
  PRIMARY KEY (po_number, seq)
);
CREATE INDEX idx_po_inc_number ON po_increases(po_number);

CREATE TABLE cell_flags (
  person_id      INTEGER NOT NULL REFERENCES people(id),
  cal_year       INTEGER NOT NULL,
  semester       TEXT NOT NULL,
  ignore_warning INTEGER NOT NULL DEFAULT 0,
  PRIMARY KEY (person_id, cal_year, semester)
);

-- A per-year budget you set yourself, split into salary and supplies. Distinct from
-- `budgets`, which is the category-level plan read off the spreadsheet's Budget rows.
CREATE TABLE grant_budgets (
  grant_code  TEXT NOT NULL,
  fiscal_year INTEGER NOT NULL,
  salary      REAL NOT NULL DEFAULT 0,
  supplies    REAL NOT NULL DEFAULT 0,
  -- travel is budgeted as its own line, not derived from person-months
  travel      REAL NOT NULL DEFAULT 0,
  note        TEXT,
  PRIMARY KEY (grant_code, fiscal_year)
);

-- ---------- the administration's own ledger ----------
-- An expense-detail export from the university's finance system, supplied by the
-- department's admin staff. This is the institution's record of what has been charged
-- to a fund, and it is the authority: the lab's own order log is a request to spend,
-- this is what the university says actually left the account.
--
-- Deliberately NEVER counted in any balance, runway or projection. It exists to be
-- compared against `transactions`/`travel`/`effort`, not to replace them - the two are
-- kept side by side so a disagreement stays visible instead of being averaged away.
CREATE TABLE admin_files (
  id            INTEGER PRIMARY KEY,
  filename      TEXT NOT NULL,
  sha           TEXT,                  -- content hash, so a re-drop of the same file is a no-op
  project_number TEXT,                 -- the fund it covers, when it covers exactly one
  imported_at   TEXT,
  row_count     INTEGER,
  total         REAL,
  min_date      TEXT,
  max_date      TEXT
);

CREATE TABLE admin_charges (
  id            INTEGER PRIMARY KEY,
  -- Stable identity for one charge. Statements overlap in time, so the same charge
  -- arrives again in next month's file; this is what stops it being counted twice.
  key           TEXT NOT NULL UNIQUE,
  file_id       INTEGER REFERENCES admin_files(id),
  grant_id      INTEGER REFERENCES grants(id),
  project_number TEXT,                 -- kept raw even when it matches no grant we know
  txn_number    TEXT,                  -- the finance system's transaction id
  txn_source    TEXT,                  -- the finance system that produced it, e.g. a payables
                                       -- system or an internal service-centre billing
  exp_category  TEXT,                  -- Equipment | Other Direct Costs | Salaries & Wages | Travel
  exp_type      TEXT,                  -- the finer account line, e.g. 'ODC: Supplies Laboratory'
  category      TEXT REFERENCES categories(name),   -- mapped onto the lab's own categories
  task          TEXT,                  -- the finance system's task name, e.g. a startup or research task
  task_number   TEXT,
  item_date     TEXT,                  -- Expenditure Item Date: when the charge was incurred
  gl_date       TEXT,                  -- GL Accounting Date: when it posted to the books
  employee_raw  TEXT,
  person_id     INTEGER REFERENCES people(id),
  supplier      TEXT,
  comment       TEXT,
  amount        REAL NOT NULL DEFAULT 0,
  -- salary lines have no counterpart in the order log - they are compared against
  -- `effort` at the category level instead of being matched line by line
  kind          TEXT NOT NULL DEFAULT 'nonsalary'
                CHECK (kind IN ('salary','nonsalary')),
  -- a +X/-X pair that moves a charge between account lines. Real in the ledger,
  -- but net zero, and it must not be reported as unlogged spending
  reclass       INTEGER NOT NULL DEFAULT 0,
  source_row    INTEGER
);
CREATE INDEX idx_admin_grant  ON admin_charges(grant_id);
CREATE INDEX idx_admin_amount ON admin_charges(amount);
CREATE INDEX idx_admin_date   ON admin_charges(item_date);

-- ---------- data quality ----------
CREATE TABLE issues (
  id       INTEGER PRIMARY KEY,
  severity TEXT NOT NULL,      -- error | warning | info
  area     TEXT NOT NULL,
  locator  TEXT,               -- sheet!cell or sheet!row
  detail   TEXT NOT NULL,
  -- stable identity for one problem with one row, so it can be dismissed and stay
  -- dismissed across re-imports
  key      TEXT
);

-- ---------- convenience views ----------
-- base + fringe (if applied) + tuition (if applied), and the per-month figure that
-- turns a person-month assignment into dollars.
-- Tuition remission applies to graduate students only. Enforcing that here rather than
-- in each writer means no code path can charge tuition to a postdoc or to faculty.
CREATE VIEW v_person_cost AS
SELECT ps.person_id, p.display_name, p.role, ps.fiscal_year,
       'FY' || substr(CAST(ps.fiscal_year AS TEXT), 3, 2) AS fy_label,
       ps.base_salary, ps.fringe_rate, ps.apply_fringe, ps.tuition_rate,
       (ps.apply_tuition AND p.role IN ('grad','tbh')) AS apply_tuition,
       (p.role IN ('grad','tbh'))                      AS tuition_eligible,
       ROUND(CASE WHEN ps.apply_fringe THEN ps.base_salary * ps.fringe_rate ELSE 0 END, 2) AS fringe_amount,
       ROUND(CASE WHEN ps.apply_tuition AND p.role IN ('grad','tbh')
                  THEN ps.base_salary * ps.tuition_rate ELSE 0 END, 2) AS tuition_amount,
       ROUND(ps.base_salary
             + CASE WHEN ps.apply_fringe THEN ps.base_salary * ps.fringe_rate ELSE 0 END
             + CASE WHEN ps.apply_tuition AND p.role IN ('grad','tbh')
                    THEN ps.base_salary * ps.tuition_rate ELSE 0 END, 2) AS annual_cost,
       ROUND((ps.base_salary
             + CASE WHEN ps.apply_fringe THEN ps.base_salary * ps.fringe_rate ELSE 0 END
             + CASE WHEN ps.apply_tuition AND p.role IN ('grad','tbh')
                    THEN ps.base_salary * ps.tuition_rate ELSE 0 END) / 12.0, 2) AS monthly_cost,
       ps.rate_periods
FROM person_salary_fy ps JOIN people p ON p.id = ps.person_id;

-- The dated detail behind v_person_cost: one row per rate change, with the same derived
-- amounts. Anything pricing a specific DATE reads this; anything asking about a whole
-- fiscal year reads v_person_cost.
CREATE VIEW v_person_rate AS
SELECT ps.person_id, p.display_name, p.role, ps.fiscal_year, ps.effective_from,
       'FY' || substr(CAST(ps.fiscal_year AS TEXT), 3, 2) AS fy_label,
       ps.base_salary, ps.fringe_rate, ps.apply_fringe, ps.tuition_rate,
       (ps.apply_tuition AND p.role IN ('grad','tbh')) AS apply_tuition,
       ROUND(CASE WHEN ps.apply_fringe THEN ps.base_salary * ps.fringe_rate ELSE 0 END, 2) AS fringe_amount,
       ROUND(CASE WHEN ps.apply_tuition AND p.role IN ('grad','tbh')
                  THEN ps.base_salary * ps.tuition_rate ELSE 0 END, 2) AS tuition_amount,
       ROUND(ps.base_salary
             + CASE WHEN ps.apply_fringe THEN ps.base_salary * ps.fringe_rate ELSE 0 END
             + CASE WHEN ps.apply_tuition AND p.role IN ('grad','tbh')
                    THEN ps.base_salary * ps.tuition_rate ELSE 0 END, 2) AS annual_cost,
       ROUND((ps.base_salary
             + CASE WHEN ps.apply_fringe THEN ps.base_salary * ps.fringe_rate ELSE 0 END
             + CASE WHEN ps.apply_tuition AND p.role IN ('grad','tbh')
                    THEN ps.base_salary * ps.tuition_rate ELSE 0 END) / 12.0, 2) AS monthly_cost,
       ps.notes
FROM person_salary ps JOIN people p ON p.id = ps.person_id;

-- Draw-down on the sources awarded in time rather than money. Same shape as before the
-- two tables were merged, so everything reading it keeps working; it now finds its rows
-- in `grants` and joins on grant_id, which is a real key, instead of on a raw code string.
CREATE VIEW v_pool_usage AS
SELECT g.code, g.name, g.kind, g.total_person_months, g.covers_fringe,
       COALESCE(u.used_pm, 0)      AS used_person_months,
       CASE WHEN g.total_person_months IS NULL THEN NULL
            ELSE g.total_person_months - COALESCE(u.used_pm, 0) END AS remaining_person_months,
       COALESCE(u.dollars, 0)      AS dollars_charged,
       COALESCE(u.n, 0)            AS assignments
FROM grants g
LEFT JOIN (SELECT grant_id, SUM(pm_salary) used_pm,
                  SUM(salary_fringe) dollars, COUNT(*) n
           FROM effort WHERE grant_id IS NOT NULL GROUP BY grant_id) u
       ON u.grant_id = g.id
WHERE g.unit = 'person_months';

CREATE VIEW v_actuals_by_grant_period AS
SELECT g.code, g.name, t.cal_year, t.semester, t.category, SUM(t.total) AS amount
FROM transactions t JOIN grants g ON g.id = t.grant_id
WHERE t.ledger_role = 'canonical'
GROUP BY g.code, t.cal_year, t.semester, t.category;

CREATE VIEW v_person_effort AS
SELECT p.display_name, p.role, e.cal_year, e.semester, e.category, e.covers,
       COALESCE(g.code, e.grant_code_raw) AS funding_source,
       e.pm_salary, e.pm_supplies, e.salary_fringe
FROM effort e
JOIN people p ON p.id = e.person_id
LEFT JOIN grants g ON g.id = e.grant_id
WHERE e.pm_salary > 0 OR e.salary_fringe > 0 OR e.pm_supplies > 0;

CREATE VIEW v_grant_burn AS
SELECT g.code, g.name, g.status, g.starting_balance,
       (SELECT COALESCE(SUM(total),0) FROM transactions t
          WHERE t.grant_id = g.id AND t.ledger_role='canonical') AS tx_spend,
       (SELECT COALESCE(SUM(total),0) FROM travel tr WHERE tr.grant_id = g.id) AS travel_spend,
       (SELECT COALESCE(SUM(salary_fringe),0) FROM effort e WHERE e.grant_id = g.id) AS salary_commit
FROM grants g;

-- The administration's spend on each fund, by the lab's own categories, so it can be
-- laid alongside v_actuals_by_grant_period without re-deriving the mapping.
CREATE VIEW v_admin_by_category AS
SELECT COALESCE(g.code, ac.project_number) AS code,
       ac.kind, ac.exp_category, ac.category,
       substr(ac.item_date, 1, 4) AS cal_year,
       COUNT(*) AS n, ROUND(SUM(ac.amount), 2) AS amount
FROM admin_charges ac
LEFT JOIN grants g ON g.id = ac.grant_id
WHERE ac.reclass = 0
GROUP BY code, ac.kind, ac.exp_category, ac.category, cal_year;
