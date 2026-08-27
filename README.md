# Lab Grants Management

A small local app for running a research lab's finances. It answers four questions:

1. **What has each grant spent?**
2. **Who is paid from which grant, and when?**
3. **How long does the funding last?**
4. **Does the university's ledger agree with mine?**

It runs on your own machine, stores everything in files you can read, and sends nothing
anywhere.

---

## ⚠️ Read this before you clone

> ### **Your copy must be a PRIVATE repository.**
>
> This app holds, by design:
>
> - **salaries, by name and by year**
> - **netIDs and people's dates in the lab**
> - **grant and fund numbers**
> - **the id of a link-shared Google Sheet — which is effectively a password to it**
> - **expense statements from your finance office, listing named salary payments**
>
> None of that is in *this* repository. All of it will be in *yours* within about ten
> minutes of using the app, because that is what the app is for.
>
> **Create your copy as a private repository, and keep it private.** A public one exposes
> your colleagues' salaries and hands anyone who finds it read access to your lab's order
> sheet.
>
> **Do not fork this repository.** A fork on GitHub is public by default and is awkward to
> make private afterwards. Use the steps below instead — they give you a clean, private
> repository with no connection to this one.

### Setting up your private copy

First create a **new private repository** on GitHub — tick *Private*, and do not add a
README or a licence. Then:

```bash
git clone https://github.com/<this-repo> lab-grants
cd lab-grants

# keep a link to this repository, so you can pull updates later...
git remote rename origin upstream
git remote set-url --push upstream DO-NOT-PUSH-YOUR-DATA-UPSTREAM

# ...and point your own pushes at your private repository
git remote add origin git@github.com:<you>/<your-private-repo>.git
git push -u origin main
```

The second line is a deliberate tripwire: `upstream` becomes fetch-only, so a stray
`git push upstream` fails loudly instead of publishing your lab's salaries.

Check it before you start work:

```bash
git remote -v
# origin    git@github.com:you/your-private-repo.git (fetch)
# origin    git@github.com:you/your-private-repo.git (push)
# upstream  https://github.com/<this-repo>          (fetch)
# upstream  DO-NOT-PUSH-YOUR-DATA-UPSTREAM          (push)
```

The app commits your settings for you as you work, so your finance history ends up in git
whether you think about it or not. That is a feature, and it is exactly why `origin` has to
be private.

### Getting later updates

```bash
git pull upstream main
```

**Your data will not conflict.** This repository ships settings under `etl/examples/`, and
the app copies them to `etl/` on first run and never touches them again. `etl/*.json` — your
people, salaries, grants, assignments — exist only in *your* repository, so an update has
nothing to collide with. The files that change on a pull are code.

If you have edited the code yourself, a pull merges as usual and any conflict is in code you
changed, which is the normal git situation and not a risk to your data.

After pulling, restart the app. If the database looks stale, press **Re-import sheets** — it
is rebuilt from your settings plus your spreadsheets, so nothing is lost by rebuilding it.

---

## Running it

```bash
python3 serve.py            # opens http://localhost:8000
```

Python 3.9 or newer. The only dependency is `openpyxl`, for reading spreadsheets:

```bash
pip3 install openpyxl
```

The first run creates your settings files from `etl/examples/`, builds an empty database,
and opens the app with nothing in it. That is the expected starting point.

From then on `etl/*.json` are yours: the app writes every edit back to them, and they are
what your database is rebuilt from. They are also the reason your repository must be
private.

## Getting your data in

The app reads two spreadsheets from `data/raw/`. Neither is included here — they are
yours.

**If you already keep your orders in a spreadsheet**, export it as `.xlsx` into
`data/raw/orders_snapshot.xlsx`. It needs a tab called **New Orders**; the columns it is
read with are listed below.

**If you are starting from nothing**, have the app write you a correctly formatted empty
one:

```bash
python3 etl/extract.py --starter-orders
```

That writes `data/raw/orders_snapshot.xlsx` with an empty **New Orders** tab, dropdowns on
the columns that have to match something, and a second tab explaining each field. Upload it
to Google Sheets and start typing, or fill it in locally.

| Column | |
|---|---|
| `Order #` | Sequential. How a row is recognised. |
| `Total Price` | **Required.** What the order cost. |
| `Date Ordered` | Sets the term and year when those are blank. |
| `Item`, `Vendor`, `Catalog #`, `Link` | What it was. |
| `Quantity`, `Price/item`, `Shipping/Fees` | Optional; checked against the total. |
| `Category` | One of the lab's budget categories. |
| `Project Number` | The grant it is charged to. |
| `Requestor` | Matched to a person. |
| `PO#`, `Date Received`, `Year`, `Semester` | Optional. |

**To have the app pull the sheet for you**, share it as *anyone with the link can view* and
set the link under **Sheets…** in the header. It checks the link before saving it, because
a sheet that is not shared answers with a login page rather than an error — which would
otherwise show up later as a corrupt import. A sheet you cannot share that way still works;
export it by hand and press **Re-import sheets**.

---

## How it works

The database is **always a pure function of your spreadsheets plus your settings files**.
Every edit you make in the app is written to `etl/*.json` and re-applied on every import, so
a re-import can never silently discard your work — and deleting the database costs you
nothing.

```
Your Google Sheets ──▶ data/raw/*.xlsx ──┐
                                          ├──▶ etl/extract.py ──▶ db/grants.db ──▶ the app
Your settings ──▶ etl/*.json ─────────────┘
```

| Path | What it is |
|---|---|
| `serve.py` | The app: a JSON API and a static file server, standard library only |
| `web/index.html` | The whole front end, in one file |
| `etl/extract.py` | Parses the spreadsheets, and audits them on the way through |
| `etl/spans.py` | The calendar: terms, fiscal years, date ranges |
| `etl/*.json` | **Your settings.** Everything the app writes back. Yours alone |
| `etl/examples/` | The starting shape of each settings file. Never touched after first run |
| `etl/settings.py` | Creates the live settings files from those examples |
| `db/schema.sql` | The data model |
| `analysis/runway.py` | Funding projections; also runnable on its own |
| `analysis/audit.py` | Reconciles your finance office's statements against your own log |
| `tools/` | Not shipped here — see the source repository |

## What it does

**Funding sources.** Grants measured in **dollars**, and support measured in
**person-months** — a training grant, a fellowship, months your department has committed.
Both live in one list; what differs is the unit. A person-month source holds no balance, so
it never reduces one and never appears in a dollar runway.

**Who is paid from what.** A grid of people against terms. Assign a whole term, part of one
by exact dates, or a **funding run** — one source held across a date range that covers as
many terms as it likes, expanded into the terms it touches. Editing a single term takes it
out of the run and leaves the rest alone.

**Salary.** Entered by fiscal year, with fringe and tuition rates that can differ each year.
A rate can also start on an exact date, so a raise landing mid-year is expressible; a term
is then costed at the rate in force on its own days.

**The calendar is yours.** Term boundaries, each term's length in person-months, and the
fiscal-year start are settings, not assumptions in the code. The defaults are Spring 4.5
months / Summer 3 / Fall 4.5 with a fiscal year starting 1 July, but nothing depends on
that.

**Runway.** For each fund, walks forward term by term subtracting committed salary and a
trailing average of non-salary burn, and reports when it crosses zero. Pending grants are
tracked and shown but never counted unless you switch on what-if mode.

**Audit.** Compares your finance office's expense statements against your own order log and
explains the gap: charged before your log opens, charged but not logged, logged but not yet
charged, matched at a different amount. The statement is never added to a balance — it is
held beside your record so a disagreement stays visible instead of being averaged away.

---

## Two machines

Git is how two machines stay in step — not a syncing folder, which corrupts a `.git`
directory and cannot give you history.

```bash
git pull      # before you start
git push      # when you finish
```

The database is deliberately not tracked. It lives outside the project directory and each
machine builds its own. Set `GM_STATE` or `GM_DB` to move it.

**Do not run the app on both machines at once.** Both would commit to the same files.

---

## Licence and expectations

Shared as-is, in the hope it is useful. It was written for one lab's way of working and
makes assumptions that may not be yours — read `db/schema.sql` and
[`etl/spans.py`](etl/spans.py) before trusting a number that matters.

No warranty, and **no responsibility for what you put in your copy of it**. See the warning
at the top: your copy must be private.
