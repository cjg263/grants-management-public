#!/usr/bin/env python3
"""
Funding runway projection.

For each grant, walks forward semester by semester subtracting:
  - salary+fringe committed to that grant in the `effort` table
  - non-salary spend, either the budgeted amount for that award period
    or a trailing-average burn rate (whichever the caller asks for)
and reports the semester in which the balance goes negative.

  python3 analysis/runway.py                 # per-grant table + lab total
  python3 analysis/runway.py --json out.json # machine-readable
"""
import argparse, json, os, sqlite3, sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DB = os.environ.get("GM_DB") or os.path.join(
    os.environ.get("GM_STATE") or os.path.expanduser(
        "~/Library/Application Support/GrantsManagement"), "grants.db")
# The calendar - term boundaries, term lengths, where the fiscal year starts - is defined
# once in etl/calendar.json and read through etl/spans.py. Nothing here restates it.
sys.path.insert(0, os.path.join(ROOT, "etl"))
import spans as SPAN


def SEMS():
    return SPAN.names()


def periods(start=(2025, "Spring"), n=30):
    y, s = start
    names = SEMS()
    i = SPAN.index_of(s)
    for _ in range(n):
        yield y, names[i]
        i += 1
        if i == len(names):
            i = 0
            y += 1


def pkey(y, s):
    return y * 10 + SPAN.index_of(s)


class Runway:
    def __init__(self, db=DB, today=(2026, "Summer")):
        self.cx = sqlite3.connect(db)
        self.cx.row_factory = sqlite3.Row
        self.today = today
        self.now = pkey(*today)

    def grants(self):
        return self.cx.execute(
            "SELECT id,code,name,status,starting_balance FROM grants "
            "WHERE starting_balance IS NOT NULL AND starting_balance > 0 ORDER BY status, name").fetchall()

    def spent_to_date(self, gid):
        tx = self.cx.execute(
            "SELECT COALESCE(SUM(total),0) FROM transactions "
            "WHERE grant_id=? AND ledger_role='canonical'", (gid,)).fetchone()[0]
        tr = self.cx.execute("SELECT COALESCE(SUM(total),0) FROM travel WHERE grant_id=?", (gid,)).fetchone()[0]
        sal = self.cx.execute(
            "SELECT COALESCE(SUM(salary_fringe),0) FROM effort WHERE grant_id=? "
            "AND (cal_year*10 + " + SPAN.sql_order("semester") + ") <= ?",
            (gid, self.now)).fetchone()[0]
        return tx, tr, sal

    def future_salary(self, gid):
        """committed salary+fringe per future semester, from the effort assignments"""
        out = {}
        for r in self.cx.execute(
                "SELECT cal_year,semester,SUM(salary_fringe) amt FROM effort "
                "WHERE grant_id=? GROUP BY cal_year,semester", (gid,)):
            k = pkey(r["cal_year"], r["semester"])
            if k > self.now:
                out[k] = out.get(k, 0) + (r["amt"] or 0)
        return out

    def nonsalary_burn(self, gid):
        """average non-salary $ per semester over the last 4 semesters with activity"""
        rows = self.cx.execute(
            """SELECT cal_year, semester, SUM(total) amt FROM transactions
               WHERE grant_id=? AND ledger_role='canonical' AND cal_year IS NOT NULL
                 AND category <> 'Salaries & Fringe'
               GROUP BY cal_year, semester ORDER BY cal_year DESC, semester DESC""", (gid,)).fetchall()
        vals = [r["amt"] for r in rows if r["amt"]][:4]
        return sum(vals) / len(vals) if vals else 0.0

    def budgeted_nonsalary(self, gid):
        """total non-salary budget still on the books for this grant"""
        return self.cx.execute(
            """SELECT COALESCE(SUM(b.amount),0) FROM budgets b
               JOIN grant_years gy ON gy.id=b.grant_year_id
               WHERE gy.grant_id=? AND b.category <> 'Salaries & Fringe'""", (gid,)).fetchone()[0]

    def project(self, g, mode="commitments"):
        gid = g["id"]
        tx, tr, sal = self.spent_to_date(gid)
        spent = tx + tr + sal
        bal = (g["starting_balance"] or 0) - spent
        fsal = self.future_salary(gid)
        burn = self.nonsalary_burn(gid)
        traj, exhausted = [], None
        for y, s in periods((self.today[0], self.today[1]), 24):
            k = pkey(y, s)
            if k <= self.now:
                continue
            out = fsal.get(k, 0.0)
            if mode == "commitments":
                out += burn
            bal -= out
            traj.append({"year": y, "semester": s, "outflow": round(out, 2), "balance": round(bal, 2)})
            if bal < 0 and exhausted is None:
                exhausted = f"{s} {y}"
        return {
            "code": g["code"], "name": g["name"], "status": g["status"],
            "starting_balance": round(g["starting_balance"] or 0, 2),
            "spent_supplies": round(tx, 2), "spent_travel": round(tr, 2), "spent_salary": round(sal, 2),
            "spent_total": round(spent, 2),
            "balance_now": round((g["starting_balance"] or 0) - spent, 2),
            "committed_future_salary": round(sum(fsal.values()), 2),
            "nonsalary_burn_per_semester": round(burn, 2),
            "unspent_nonsalary_budget": round(self.budgeted_nonsalary(gid), 2),
            "exhausted": exhausted,
            "trajectory": traj,
        }

    def unfunded_effort(self):
        """Person-semesters paid by support that costs the lab's own funds nothing.

        These are the sources awarded in person-months - a T32 slot, a fellowship, months
        the department has committed. They live in `grants` alongside everything else, but
        they hold time rather than money, so they never reduce a balance and never appear
        in the runway above. Real support; not your money.

        A source that is neither a known grant nor a declared one still shows up here,
        under its raw code, rather than being silently dropped.
        """
        return self.cx.execute(
            """SELECT COALESCE(g.code, e.grant_code_raw, '(blank)') src,
                      COALESCE(g.name, '- not a declared funding source -') name,
                      ROUND(SUM(e.pm_salary),2) pm, COUNT(*) n, ROUND(SUM(e.salary_fringe),2) amt
               FROM effort e LEFT JOIN grants g ON g.id = e.grant_id
               WHERE (e.pm_salary>0 OR e.salary_fringe>0)
                 AND (g.unit = 'person_months' OR e.grant_id IS NULL)
               GROUP BY src ORDER BY amt DESC""").fetchall()

    def people_coverage(self):
        """for each person, the last semester they have any salary source at all"""
        return self.cx.execute(
            """SELECT p.display_name, p.role, p.status,
                      MAX(e.cal_year*10 + """ + SPAN.sql_order("e.semester") + """) k,
                      COUNT(DISTINCT COALESCE(g.code,e.grant_code_raw)) sources
               FROM people p
               LEFT JOIN effort e ON e.person_id=p.id AND (e.pm_salary>0 OR e.salary_fringe>0)
               LEFT JOIN grants g ON g.id=e.grant_id
               WHERE p.role IN ('grad','postdoc','staff','pi','tbh')
               GROUP BY p.id ORDER BY k""").fetchall()


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--db", default=DB)
    ap.add_argument("--mode", choices=["commitments", "salary-only"], default="commitments",
                    help="commitments = committed salary + trailing supply burn; salary-only = salary only")
    ap.add_argument("--json")
    a = ap.parse_args()

    R = Runway(a.db)
    res = [R.project(g, a.mode) for g in R.grants()]

    W = 118
    print("=" * W)
    print(f"FUNDING RUNWAY   (as of Summer 2026, mode={a.mode})")
    print("=" * W)
    print(f"{'grant':34} {'award':>12} {'spent':>12} {'balance':>13} {'committed':>12} {'burn/sem':>10} {'runs out':>11}")
    print("-" * W)
    act = [r for r in res if r["status"] == "active"]
    unc = [r for r in res if r["status"] == "unconfirmed"]
    pend = [r for r in res if r["status"] == "pending"]
    for group, label in ((act, "ACTIVE (has a dedicated tab)"),
                         (unc, "UNCONFIRMED - on 'Main' only, awarded status unknown"),
                         (pend, "PENDING / NOT YET AWARDED")):
        if not group:
            continue
        print(f"\n  -- {label} --")
        for r in sorted(group, key=lambda x: -x["starting_balance"]):
            print(f"{r['name'][:34]:34} {r['starting_balance']:>12,.0f} {r['spent_total']:>12,.0f} "
                  f"{r['balance_now']:>13,.0f} {r['committed_future_salary']:>12,.0f} "
                  f"{r['nonsalary_burn_per_semester']:>10,.0f} {(r['exhausted'] or 'beyond 2032'):>11}")
    print("-" * W)
    tot_a = sum(r["balance_now"] for r in act)
    print(f"{'TOTAL ACTIVE BALANCE':34} {sum(r['starting_balance'] for r in act):>12,.0f} "
          f"{sum(r['spent_total'] for r in act):>12,.0f} {tot_a:>13,.0f} "
          f"{sum(r['committed_future_salary'] for r in act):>12,.0f} "
          f"{sum(r['nonsalary_burn_per_semester'] for r in act):>10,.0f}")

    # lab-wide runway: pool all active money against all committed outflow
    print("\n" + "=" * W)
    print("LAB-WIDE POOLED RUNWAY (all active grants treated as one pot)")
    print("=" * W)
    pool = tot_a
    bysem = {}
    for r in act:
        for t in r["trajectory"]:
            bysem.setdefault((t["year"], t["semester"]), 0)
            bysem[(t["year"], t["semester"])] += t["outflow"]
    print(f"{'semester':16} {'outflow':>14} {'pooled balance':>18}")
    print("-" * 50)
    gone = None
    for (y, s), out in sorted(bysem.items(), key=lambda kv: pkey(*kv[0])):
        pool -= out
        flag = ""
        if pool < 0 and gone is None:
            gone, flag = f"{s} {y}", "  <-- exhausted"
        print(f"{s+' '+str(y):16} {out:>14,.0f} {pool:>18,.0f}{flag}")
        if pool < -200000:
            break
    print("-" * 50)
    print(f"Pooled active funding is exhausted in: {gone or 'beyond the projection window'}")
    if unc:
        print(f"\nNOTE: ${sum(r['balance_now'] for r in unc):,.0f} across {len(unc)} UNCONFIRMED grant(s) is "
              f"excluded above.\n      Confirm which are actually awarded - it changes this answer completely.")

    print("\n" + "=" * W)
    print("SALARY PAID FROM SOURCES AWARDED IN TIME, NOT MONEY")
    print("=" * W)
    print("(real support, but it draws down no balance above)")
    for r in R.unfunded_effort():
        print(f"  {r['src'][:34]:34} {r['pm'] or 0:>6,.1f} mo  {r['n']:>3} person-semesters"
              f"   ${r['amt'] or 0:>12,.2f}")

    print("\n" + "=" * W)
    print("PEOPLE: LAST SEMESTER WITH ANY SALARY SOURCE")
    print("=" * W)
    for r in R.people_coverage():
        k = r["k"]
        when = f"{SEMS()[k % 10]} {k // 10}" if k else "no salary rows"
        print(f"  {r['display_name'][:36]:36} {str(r['role'] or '-'):9} {str(r['status']):13} {when:>14}"
              f"   {r['sources']} source(s)")

    if a.json:
        json.dump(res, open(a.json, "w"), indent=2)
        print(f"\n-> {a.json}")


if __name__ == "__main__":
    main()
