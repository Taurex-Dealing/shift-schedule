"""
Build Jan27 from the Excel master and add it to the live shift-schedule tool.

Staffing: 13 (Dec26's 12 + Mitchell, who sits in the row under Sarang - Excel offset 10).
1 Jan 2027 = Friday: Mon 28 - Thu 31 Dec live on the December26 sheet, so the first block is
[_, _, _, _, 1, 2, 3] (Oct26 / May26 precedent). January ends on Sun 31, so there is no spill.

First month of 2027, so on top of the usual plumbing (month button + getMonthInfo entry +
embedded data + BUILD_TS) this also patches BOTH HTML files to:
  - use the month's own year on the Weekend Shifts tab (was hard-coded 2026);
  - open on Dec26 until 1 Jan 2027 and on Jan27 from then on (built 10 days early).

Also re-mirrors Dec26 weekend_shifts into the Dec26 main grid Sat/Sun cells (fill-only:
only null cells are filled, nothing is overwritten) - Weekend-tab edits never reach the grid.

Run modes:
  python build_january.py            -> DRY RUN: extract + validate, no writes
  python build_january.py --write    -> write data.json + v.txt + patch both HTML files
Sandbox test: set SCHED_REPO (a copy of the repo) and SCHED_XLSX (a copy of the workbook).
"""
import json, time, re, os, sys
import openpyxl

LIVE_REPO = r'C:\Users\SeanConway\td-schedule'
REPO = os.environ.get('SCHED_REPO', LIVE_REPO)
XLSX = os.environ.get('SCHED_XLSX', r'C:\Global Management Folder\Compenstaions calculations 2026 new.xlsx')
DJ   = os.path.join(REPO, 'data.json')

SHEET, KEY, PREV_KEY, SUFFIX = 'January27', 'Jan27', 'Dec26', '01'

# Row layout (same as Sep-Dec sheets, Mitchell in the old blank offset 10): blanks at offsets 6 and 13.
EXCEL_ORDER = ["Hristo","Victor","Stanimir","Ognyan","Petar",None,
               "Matthew","Win","Sarang","Mitchell","Adam Nor","Afnan",
               None,"Andrey","Sean"]
OUTPUT_ORDER = [n for n in EXCEL_ORDER if n]

# hdr row -> (label, expected January dates Mon..Sun; None = December days)
WEEKS = [
    (3,  "Jan 1-3",   [None, None, None, None, 1, 2, 3]),
    (19, "Jan 4-10",  [4, 5, 6, 7, 8, 9, 10]),
    (35, "Jan 11-17", [11, 12, 13, 14, 15, 16, 17]),
    (51, "Jan 18-24", [18, 19, 20, 21, 22, 23, 24]),
    (67, "Jan 25-31", [25, 26, 27, 28, 29, 30, 31]),
]
# Fri 1 Jan (New Year) is BLANK for everyone (Sean, 22 Dec 2026) -> 20 filled weekday cells, not 21.
EXPECT_STAFF, EXPECT_WEEKEND, EXPECT_WEEKDAYS = 13, 10, 20
# New Year weekend Sat 2 / Sun 3 Jan: everyone OFF (Sean, 22 Dec 2026). The two dates stay on the
# Weekend Shifts tab as empty rows so they can still be filled from the site if plans change.
NO_COVER = {"02.01", "03.01"}

ROLE = {
    "Morning (7 MYT)": "night",
    "Morning Shift":   "morning",
    "Evening Shift":   "afternoon",
}
ROLE_TO_SHIFT = {v: k for k, v in ROLE.items()}

def clean(v):
    if v is None:
        return None
    s = str(v).strip()
    return s if s != '' else None

def extract():
    wb = openpyxl.load_workbook(XLSX, data_only=True)
    ws = wb[SHEET]
    weeks, weekend_shifts, problems = [], [], []

    for hdr, label, dates in WEEKS:
        # sanity: Excel header day numbers must match expected January dates (and be blank for December days)
        for i, c in enumerate(range(2, 9)):
            v = ws.cell(hdr, c).value
            v = int(v) if isinstance(v, (int, float)) else None
            if v != dates[i]:
                raise SystemExit(f"Header row {hdr} col {c}: expected {dates[i]}, Excel has {v}")
        staff = []
        wknd = {5: {}, 6: {}}
        for off in range(1, 16):
            r = hdr + off
            name = clean(ws.cell(r, 1).value)
            if name != EXCEL_ORDER[off-1]:
                raise SystemExit(f"Row {r}: expected {EXCEL_ORDER[off-1]!r}, got {name!r}")
            if name is None:
                continue
            shifts = []
            for i, c in enumerate(range(2, 9)):
                if dates[i] is None:
                    shifts.append(None)  # December days -> null regardless of cell content
                else:
                    shifts.append(clean(ws.cell(r, c).value))
            for idx in (5, 6):
                if dates[idx] is not None and shifts[idx] is not None:
                    wknd[idx][name] = shifts[idx]
            staff.append({"name": name, "shifts": shifts})
        weeks.append({"week": label, "dates": dates, "staff": staff})
        for idx in (5, 6):
            if dates[idx] is None:
                continue
            slot = {"night": "", "morning": "", "afternoon": ""}
            for nm, sh in wknd[idx].items():
                role = ROLE.get(sh)
                if role is None:
                    problems.append(f"{label} {dates[idx]:02d}.{SUFFIX}: unmapped weekend shift {sh!r} for {nm}")
                    continue
                if slot[role]:
                    problems.append(f"{label} {dates[idx]:02d}.{SUFFIX}: role {role} double-booked ({slot[role]} & {nm})")
                slot[role] = nm
            weekend_shifts.append({"date": f"{dates[idx]:02d}.{SUFFIX}", **slot})
    return {"weeks": weeks, "staff_order": OUTPUT_ORDER, "weekend_shifts": weekend_shifts}, problems

def validate(new):
    print("=== VALIDATION ===")
    ok = True
    sp = 0
    for w in new['weeks']:
        dts = [d for d in w['dates'] if d is not None]
        if dts != sorted(dts):
            print(f"  !! spillover/order issue in {w['week']}: {w['dates']}")
            sp += 1
    alld = sorted(d for w in new['weeks'] for d in w['dates'] if d is not None)
    if alld != list(range(1, 32)):
        print(f"  !! January dates not exactly 1..31: {alld}")
        sp += 1
    print(f"  spillover check: {'PASS' if sp==0 else 'FAIL'}")
    ok &= sp == 0
    n = len(new['staff_order'])
    print(f"  staff_order count: {n} (expect {EXPECT_STAFF}): {'PASS' if n==EXPECT_STAFF else 'FAIL'}")
    ok &= n == EXPECT_STAFF
    wk = len(new['weekend_shifts'])
    print(f"  weekend_shifts entries: {wk} (expect {EXPECT_WEEKEND}): {'PASS' if wk==EXPECT_WEEKEND else 'FAIL'}")
    ok &= wk == EXPECT_WEEKEND
    nights = [e['date'] for e in new['weekend_shifts'] if not e['night'] and e['date'] not in NO_COVER]
    print(f"  every weekend day has a night (MYT) worker (bar {sorted(NO_COVER)}): {'PASS' if not nights else 'FAIL '+str(nights)}")
    ok &= not nights
    worked = [e['date'] for e in new['weekend_shifts'] if e['date'] in NO_COVER and (e['night'] or e['morning'] or e['afternoon'])]
    print(f"  New Year weekend off for everyone: {'PASS' if not worked else 'FAIL '+str(worked)}")
    ok &= not worked
    print(f"  per-staff weekday cell coverage (Mon-Fri non-null, expect {EXPECT_WEEKDAYS}):")
    for s_name in new['staff_order']:
        cnt = 0
        for w in new['weeks']:
            st = next((x for x in w['staff'] if x['name']==s_name), None)
            if st:
                cnt += sum(1 for v in st['shifts'][:5] if v is not None)
        flag = '' if cnt == EXPECT_WEEKDAYS else '   <-- CHECK'
        print(f"     {s_name:12} {cnt}{flag}")
        ok &= cnt == EXPECT_WEEKDAYS
    return ok

def mirror_prev_weekends(data, apply):
    """Fill-only: copy PREV_KEY weekend_shifts into its grid Sat/Sun cells where the cell is null."""
    month = data[PREV_KEY]
    by_day = {}
    for e in month['weekend_shifts']:
        day = int(e['date'].split('.')[0])
        for role, shift in ROLE_TO_SHIFT.items():
            if e.get(role):
                by_day.setdefault(day, {})[e[role]] = shift
    fills, clashes = [], []
    for w in month['weeks']:
        for idx in (5, 6):
            d = w['dates'][idx]
            if d is None:
                continue
            for st in w['staff']:
                want = by_day.get(d, {}).get(st['name'])
                have = clean(st['shifts'][idx])
                if want and have is None:
                    fills.append(f"{PREV_KEY} {d:02d}: {st['name']} -> {want}")
                    if apply:
                        st['shifts'][idx] = want
                elif have != want:
                    clashes.append(f"{PREV_KEY} {d:02d}: {st['name']} grid={have!r} weekend_tab={want!r} (left as is)")
    return fills, clashes

def patch_html(fp, data_json_str, ts):
    html = open(fp, encoding='utf-8').read()
    # 1) month button (Dec stays the statically-active one; the page picks the right month on load)
    if 'data-month="Jan27"' not in html:
        html, c = re.subn(
            r'(<button class="month-btn(?: active)?" data-month="Dec26" onclick="switchMonth\(\'Dec26\'\)">Dec 2026</button>)',
            lambda m: m.group(1) + '\n    <button class="month-btn" data-month="Jan27" onclick="switchMonth(\'Jan27\')">Jan 2027</button>',
            html, count=1)
        assert c == 1, f"{fp}: month button not inserted"
    # 2) default month: December until 1 Jan 2027, then January
    if "'Jan27' : 'Dec26'" not in html:
        html, c = re.subn(r"var currentMonth = 'Dec26';",
                          lambda m: "var currentMonth = (new Date() >= new Date(2027, 0, 1)) ? 'Jan27' : 'Dec26';",
                          html)
        assert c == 1, f"{fp}: currentMonth not updated"
    if 'switchMonth(currentMonth);' not in html:
        html, c = re.subn(r"\nrender\(\);(\r?\n// Auto-load fresh data from server on startup)",
                          lambda m: "\nswitchMonth(currentMonth);" + m.group(1), html)
        assert c == 1, f"{fp}: start-up render not switched to switchMonth"
    # 3) getMonthInfo entry
    if "monthKey === 'Jan27'" not in html:
        html, c = re.subn(
            r"(  if \(monthKey === 'Dec26'\))",
            lambda m: "  if (monthKey === 'Jan27') return { year: 2027, month: 0, name: 'January 2027', days: 31 };\n" + m.group(1),
            html, count=1)
        assert c == 1, f"{fp}: getMonthInfo not updated"
    # 4) Weekend Shifts tab: day names from the month's own year
    if 'new Date(2026, mon, day)' in html:
        html, c = re.subn(r"new Date\(2026, mon, day\)",
                          lambda m: "new Date(getMonthInfo(currentMonth).year, mon, day)", html)
        assert c == 1, f"{fp}: weekend-tab year not patched exactly once ({c})"
    assert 'new Date(getMonthInfo(currentMonth).year, mon, day)' in html, f"{fp}: weekend-tab year patch missing"
    # 5) embedded data + build stamp
    html, c = re.subn(r'var EMBEDDED_DATA = \{.*?\n\};',
                      lambda m: 'var EMBEDDED_DATA = ' + data_json_str + ';', html, count=1, flags=re.DOTALL)
    assert c == 1, f"{fp}: EMBEDDED_DATA not replaced"
    html, c = re.subn(r"var BUILD_TS = '\d+';", f"var BUILD_TS = '{ts}';", html)
    assert c >= 1, f"{fp}: BUILD_TS not replaced"
    open(fp, 'w', encoding='utf-8').write(html)
    print(f"{os.path.basename(fp)} patched (button + default month + getMonthInfo + weekend year + data + BUILD_TS={ts})")

if __name__ == '__main__':
    new, problems = extract()
    if problems:
        print("!!! WEEKEND ROLE PROBLEMS:")
        for p in problems: print("   ", p)
        print()
    print(json.dumps(new['weekend_shifts'], indent=1))
    ok = validate(new)

    data = json.load(open(DJ, encoding='utf-8'))
    write = '--write' in sys.argv
    fills, clashes = mirror_prev_weekends(data, apply=write)
    print(f"\n=== {PREV_KEY} weekend mirror (fill-only): {len(fills)} grid cells ===")
    for f in fills: print("   ", f)
    for c in clashes: print("    NOTE", c)

    if write:
        if problems or not ok:
            raise SystemExit("Refusing to write: resolve problems above first.")
        if 'SCHED_XLSX' in os.environ and os.path.normcase(os.path.abspath(REPO)) == os.path.normcase(LIVE_REPO):
            raise SystemExit("Refusing to write: SCHED_XLSX override on the live repo is for dry-runs only.")
        if KEY in data:
            print(f"NOTE: {KEY} already in data.json - replacing it.")
        data[KEY] = new
        json.dump(data, open(DJ, 'w', encoding='utf-8'), indent=2, ensure_ascii=False)
        print(f"\ndata.json written ({KEY} added; {PREV_KEY} weekend cells mirrored; other months untouched).")
        ts = str(int(time.time()))
        open(os.path.join(REPO, 'v.txt'), 'w').write(ts)
        print("v.txt:", ts)
        data_json_str = json.dumps(data, indent=2, ensure_ascii=False)
        for hf in ['index.html', 'management.html']:
            patch_html(os.path.join(REPO, hf), data_json_str, ts)
        print("\n=== WRITE COMPLETE ===")
