"""Add Mitchell (Dubai) to Dec26 directly under Sarang, shifts copied from Sarang's weekdays (no weekend cells).
Works on the LIVE data.json (keeps browser edits) - does NOT re-extract from Excel.
  python add_mitchell.py          -> dry run + checks
  python add_mitchell.py --write  -> data.json + v.txt + both HTML files (one BUILD_TS)"""
import json, os, re, sys, time, copy
REPO = os.path.dirname(os.path.abspath(__file__)); DJ = os.path.join(REPO, 'data.json')
NEW, AFTER, MONTH = 'Mitchell', 'Sarang', 'Dec26'
old = json.load(open(DJ, encoding='utf-8')); data = copy.deepcopy(old); m = data[MONTH]
if NEW in m['staff_order']:
    raise SystemExit(f"{NEW} is already in {MONTH} - nothing to do.")
m['staff_order'].insert(m['staff_order'].index(AFTER) + 1, NEW)
for w in m['weeks']:
    names = [s['name'] for s in w['staff']]; i = names.index(AFTER)
    src = w['staff'][i]['shifts']
    w['staff'].insert(i + 1, {'name': NEW, 'shifts': [src[k] if k < 5 else None for k in range(7)]})
# ---- checks
ok = True
def chk(label, cond):
    global ok; ok &= bool(cond); print(f"  {label}: {'PASS' if cond else 'FAIL'}")
chk("other months untouched", all(old[k] == data[k] for k in old if k != MONTH))
chk("weekend_shifts untouched", old[MONTH]['weekend_shifts'] == m['weekend_shifts'])
chk("staff_order 13, Mitchell right after Sarang", len(m['staff_order']) == 13 and m['staff_order'][m['staff_order'].index(AFTER) + 1] == NEW)
strip = copy.deepcopy(m); strip['staff_order'].remove(NEW)
for w in strip['weeks']: w['staff'] = [s for s in w['staff'] if s['name'] != NEW]
chk("removing Mitchell gives back the live Dec26 exactly", strip == old[MONTH])
days = sum(1 for w in m['weeks'] for s in w['staff'] if s['name'] == NEW for k in range(5) if s['shifts'][k] and w['dates'][k])
sar = sum(1 for w in m['weeks'] for s in w['staff'] if s['name'] == AFTER for k in range(5) if s['shifts'][k] and w['dates'][k])
chk(f"Mitchell weekday shifts = {days} (Sarang {sar}, expect 23)", days == sar == 23)
chk("every week: 13 rows, order matches staff_order", all([s['name'] for s in w['staff']] == m['staff_order'] for w in m['weeks']))
chk("no shift on a null date", all(not (s['shifts'][k] and w['dates'][k] is None) for w in m['weeks'] for s in w['staff'] if s['name'] == NEW for k in range(7)))
for w in m['weeks']:
    print("   ", w['week'], [s['shifts'] for s in w['staff'] if s['name'] == NEW][0])
if '--write' in sys.argv:
    if not ok: raise SystemExit("Refusing to write: a check failed.")
    json.dump(data, open(DJ, 'w', encoding='utf-8'), indent=2, ensure_ascii=False)
    ts = str(int(time.time())); open(os.path.join(REPO, 'v.txt'), 'w').write(ts)
    js = json.dumps(data, indent=2, ensure_ascii=False)
    for hf in ('index.html', 'management.html'):
        fp = os.path.join(REPO, hf); html = open(fp, encoding='utf-8').read()
        html, c = re.subn(r'var EMBEDDED_DATA = \{.*?\n\};', lambda _: 'var EMBEDDED_DATA = ' + js + ';', html, count=1, flags=re.DOTALL)
        assert c == 1, f"{hf}: EMBEDDED_DATA not replaced"
        html, c = re.subn(r"var BUILD_TS = '\d+';", f"var BUILD_TS = '{ts}';", html)
        assert c >= 1, f"{hf}: BUILD_TS not replaced"
        open(fp, 'w', encoding='utf-8').write(html)
    print("WRITTEN  BUILD_TS", ts)
else:
    print("DRY RUN -", "all checks pass" if ok else "CHECK FAILED")
