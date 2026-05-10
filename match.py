"""
Fingerprint-match each job to a known injector family using a reference table.

Each entry in REFERENCE describes a part family by its resistance window, flow
window, test-pressure window, valid cylinder counts, and (for special cases)
required markers in the raw invoice text (e.g. Mercury Optimax requires paired
'Fuel N' / 'Air N' labels; Yamaha HPDI requires explicit yellow/orange markers).

Per-job pipeline:
  1. Detect markers in the raw cells (HPDI, Optimax, etc.)
  2. Parse resistance / flow / test-pressure / cylinder count
  3. Score against every reference entry
  4. Prefer specific OEM matches > twin-engine guesses > generic categories

Outputs: match status counts, identified injector types with frequencies, and
the top unmatched fingerprints (so the reference table can be expanded over time).
"""
import openpyxl
import os
import re
from collections import Counter, defaultdict
import hashlib

# Reference table of known injector families
REFERENCE = [
    # CDH210/INP-771/15710-65D00 - the UNIVERSAL marine 4-stroke 4-cyl injector
    # Used in: Yamaha F115 (2000-2015), Suzuki DF90/100/115/140, Mitsubishi Eclipse/Galant, Chrysler
    {'name': 'CDH210/INP-771 (Yamaha F115 / Suzuki DF90-140 / shared OEM)', 'r_low': 11.0, 'r_high': 16.5, 'flow_low': 33, 'flow_high': 44, 'p_low': 38, 'p_high': 50, 'count': [4, 8, 12, 16], 'cat': 'specific'},
    # CDH275/EAT152 - newer Yamaha F150
    {'name': 'CDH275/EAT152 Yamaha (F150 4-stroke 2004+)', 'r_low': 11.0, 'r_high': 16.5, 'flow_low': 41, 'flow_high': 49, 'p_low': 38, 'p_high': 50, 'count': [4, 6, 12, 16], 'cat': 'specific'},
    # Keihin OX66 - Yamaha 250HP V6 4-stroke
    {'name': 'Keihin OX66 (Yamaha 250HP V6 OX66 4-stroke)', 'r_low': 11.0, 'r_high': 13.0, 'flow_low': 76, 'flow_high': 90, 'p_low': 38, 'p_high': 45, 'count': [6, 12], 'cat': 'specific'},
    # IWP069 (high-Z, ~80ml, Harley/Mercruiser)
    {'name': 'IWP069 Magneti Marelli', 'r_low': 13.5, 'r_high': 15.5, 'flow_low': 75, 'flow_high': 85, 'p_low': 38, 'p_high': 47, 'count': None, 'cat': 'specific'},
    # Mercury Marine (Bosch 0280156081)
    {'name': 'Bosch 0280156081 Mercury Verado V8', 'r_low': 11.0, 'r_high': 12.5, 'flow_low': 40, 'flow_high': 47, 'p_low': 38, 'p_high': 42, 'count': [16], 'cat': 'specific'},
    # Mercruiser 377/5.7L V8 (GM-based marine)
    {'name': 'Mercruiser 377/5.7L V8 (GM Vortec marine)', 'r_low': 11.0, 'r_high': 14.0, 'flow_low': 37, 'flow_high': 47, 'p_low': 38, 'p_high': 47, 'count': [8], 'cat': 'specific'},
    # Optimax fuel injectors (low-Z, high pressure ratings)
    {'name': 'Mercury Optimax fuel injector', 'r_low': 1.0, 'r_high': 3.0, 'flow_low': 70, 'flow_high': 95, 'p_low': 35, 'p_high': 45, 'count': [12], 'cat': 'specific', 'requires_marker': 'optimax'},
    # HPDI (Yamaha 2-stroke direct injection)
    {'name': 'Yamaha HPDI Yellow (2-stroke DI)', 'r_low': 0.8, 'r_high': 2.5, 'flow_low': 40, 'flow_high': 70, 'p_low': 90, 'p_high': 130, 'count': [6], 'cat': 'specific', 'requires_marker': 'hpdi_yellow'},
    {'name': 'Yamaha HPDI Orange (2-stroke DI)', 'r_low': 0.8, 'r_high': 2.5, 'flow_low': 60, 'flow_high': 95, 'p_low': 90, 'p_high': 130, 'count': [6], 'cat': 'specific', 'requires_marker': 'hpdi_orange'},
    # Generic categories
    {'name': '? Twin V6 outboards 4-stroke', 'r_low': 11.0, 'r_high': 14.0, 'flow_low': 35, 'flow_high': 90, 'p_low': 38, 'p_high': 55, 'count': [12], 'cat': 'twin_engine'},
    {'name': '? Twin V8 outboards 4-stroke', 'r_low': 11.0, 'r_high': 14.0, 'flow_low': 35, 'flow_high': 95, 'p_low': 38, 'p_high': 55, 'count': [16], 'cat': 'twin_engine'},
    {'name': '? Standard MPFI 4-cyl auto', 'r_low': 11.0, 'r_high': 16.0, 'flow_low': 38, 'flow_high': 55, 'p_low': 38, 'p_high': 47, 'count': [4], 'cat': 'generic'},
    {'name': '? V6 auto MPFI', 'r_low': 11.0, 'r_high': 16.0, 'flow_low': 30, 'flow_high': 60, 'p_low': 38, 'p_high': 47, 'count': [6], 'cat': 'generic'},
    {'name': '? V8 auto MPFI', 'r_low': 11.0, 'r_high': 16.0, 'flow_low': 35, 'flow_high': 75, 'p_low': 38, 'p_high': 47, 'count': [8], 'cat': 'generic'},
    {'name': '? Marine V6/V8 outboard high-flow', 'r_low': 11.0, 'r_high': 14.0, 'flow_low': 70, 'flow_high': 95, 'p_low': 38, 'p_high': 50, 'count': [6, 8], 'cat': 'generic'},
    {'name': '? GDI direct injection', 'r_low': 0.8, 'r_high': 2.5, 'flow_low': 50, 'flow_high': 90, 'p_low': 90, 'p_high': 130, 'count': None, 'cat': 'generic'},
    {'name': '? TBI throttle-body', 'r_low': 0.8, 'r_high': 3.0, 'flow_low': 50, 'flow_high': 120, 'p_low': 8, 'p_high': 18, 'count': [2, 4], 'cat': 'generic'},
    {'name': '? Low-Z performance aftermarket', 'r_low': 0.8, 'r_high': 3.5, 'flow_low': 60, 'flow_high': 200, 'p_low': 38, 'p_high': 50, 'count': None, 'cat': 'generic'},
    {'name': '? Small motorcycle MPFI', 'r_low': 11.0, 'r_high': 17.0, 'flow_low': 10, 'flow_high': 25, 'p_low': 38, 'p_high': 50, 'count': None, 'cat': 'generic'},
]

INVOICES = [f for f in os.listdir('.') if f.endswith('.xlsx') and 'Send In' not in f and 'Injector Report' not in f and 'Injector Invoice' not in f and 'Injector Air' not in f and 'Injector OLD' not in f]

# Detect markers in each file
def detect_markers(rows):
    """Returns set of markers like 'optimax', 'hpdi_yellow', 'hpdi_orange', 'hpdi'"""
    markers = set()
    has_fuel_label = False
    has_air_label = False
    for row in rows:
        for cell in row:
            if not cell:
                continue
            s = str(cell).strip().lower()
            if re.match(r'^fuel \d+$', s):
                has_fuel_label = True
            if re.match(r'^air \d+$', s):
                has_air_label = True
            if 'hpdi' in s:
                markers.add('hpdi')
                if 'yellow' in s:
                    markers.add('hpdi_yellow')
                if 'orange' in s:
                    markers.add('hpdi_orange')
                if 'black' in s:
                    markers.add('hpdi_black')
    if has_fuel_label and has_air_label:
        markers.add('optimax')
    return markers

# Build per-injector records with markers
records = []
for fname in INVOICES:
    year_match = re.search(r'(\d{2})(\d{2})(\d{2})', fname)
    year = '20' + year_match.group(0)[4:6] if year_match and year_match.group(0)[4:6] in ('22','23','24','25','26') else None
    job_id = hashlib.md5(fname.encode()).hexdigest()[:10]

    try:
        wb = openpyxl.load_workbook(fname, data_only=True)
        ws = wb.active
        rows = list(ws.iter_rows(values_only=True))
        markers = detect_markers(rows)

        feed_type = None
        test_pressure = None
        resistances = []
        before_open = []
        after_open = []
        inj_num = None

        section = None
        for row in rows:
            if not row:
                continue
            for i, cell in enumerate(row):
                if cell and 'Inj#' in str(cell):
                    for j in range(i+1, min(i+3, len(row))):
                        if row[j]:
                            inj_num = str(row[j]).strip()
                            break
                if cell and 'Test Pressure' in str(cell):
                    for j in range(i+1, len(row)):
                        if isinstance(row[j], (int, float)) and 5 < row[j] < 250:
                            test_pressure = row[j]
                            break

            cell0 = str(row[0]) if row[0] else ''
            if 'CONTINUITY' in cell0 or 'RESISTANCE' in cell0:
                section = 'resistance'
                continue
            if '10 SECOND OPEN' in cell0 and 'BEFORE' in cell0:
                section = 'before_open'
                continue
            if '10 SECOND OPEN' in cell0 and 'AFTER' in cell0:
                section = 'after_open'
                continue
            if '60 SECOND' in cell0 or 'PULSED' in cell0:
                section = 'pulsed_skip'
                continue
            if 'LEAK' in cell0 or 'PASS' in cell0:
                section = 'leak_skip'
                continue
            if cell0.startswith(('INJ ', 'P1', 'S1', 'Fuel ', 'Air ')):
                continue

            if section in ('resistance', 'before_open', 'after_open'):
                values = [v for v in row if isinstance(v, (int, float)) and 0 < v < 200]
                if len(values) >= 2:
                    if section == 'resistance':
                        resistances = values
                    elif section == 'before_open':
                        before_open = values
                    elif section == 'after_open':
                        after_open = values

        if not resistances or not before_open:
            continue

        n = max(len(resistances), len(before_open), len(after_open))
        for i in range(n):
            records.append({
                'job_id': job_id,
                'year': year,
                'inj_num': inj_num,
                'markers': markers,
                'resistance': resistances[i] if i < len(resistances) else None,
                'before_open_ml': before_open[i] if i < len(before_open) else None,
                'after_open_ml': after_open[i] if i < len(after_open) else None,
                'test_pressure': test_pressure,
                'job_injector_count': n,
            })
    except Exception:
        pass

# Group by job
jobs = defaultdict(list)
for r in records:
    jobs[r['job_id']].append(r)

print(f'Loaded {len(records)} records across {len(jobs)} jobs')
print()

# Marker breakdown
marker_counts = Counter()
for job_id, recs in jobs.items():
    for m in recs[0]['markers']:
        marker_counts[m] += 1
print('=== MARKERS DETECTED ===')
for m, c in marker_counts.most_common():
    print(f'  {m}: {c} jobs')
print()

# Match with marker requirements
def match(rec, count, markers):
    matches = []
    for ref in REFERENCE:
        if rec['resistance'] is None or rec['before_open_ml'] is None:
            continue
        if not (ref['r_low'] <= rec['resistance'] <= ref['r_high']):
            continue
        if not (ref['flow_low'] <= rec['before_open_ml'] <= ref['flow_high']):
            continue
        if rec['test_pressure'] is not None:
            if not (ref['p_low'] <= rec['test_pressure'] <= ref['p_high']):
                continue
        if ref.get('count') and count not in ref['count']:
            continue
        if ref.get('requires_marker'):
            if ref['requires_marker'] not in markers:
                continue
        matches.append(ref['name'])
    return matches

# Apply matching
match_counter = Counter()
match_status = Counter()
unmatched_fingerprints = Counter()

for job_id, job_recs in jobs.items():
    rec = job_recs[0]
    job_count = int(rec['job_injector_count'] or 0)
    markers = rec['markers']
    job_match_set = set()

    for r in job_recs:
        m = match(r, job_count, markers)
        job_match_set.update(m)

    if not job_match_set:
        match_status['no_match'] += 1
        if rec['resistance'] and rec['before_open_ml']:
            r_b = round(rec['resistance'])
            f_b = round(rec['before_open_ml'] / 5) * 5
            p_b = int(rec['test_pressure']) if rec['test_pressure'] else 'unk'
            unmatched_fingerprints[(r_b, f_b, p_b, job_count)] += 1
    else:
        # Prefer specific over generic over twin_engine guess
        specifics = [n for n in job_match_set if not n.startswith('?') and not n.startswith('Twin')]
        twin = [n for n in job_match_set if n.startswith('? Twin')]
        generics = [n for n in job_match_set if n.startswith('?') and not n.startswith('? Twin')]
        if specifics:
            match_counter[specifics[0]] += 1
            match_status['specific'] += 1
        elif twin:
            match_counter[twin[0]] += 1
            match_status['twin_engine'] += 1
        else:
            match_counter[generics[0]] += 1
            match_status['generic'] += 1

print('=== MATCH STATUS ===')
total = len(jobs)
for s, c in match_status.most_common():
    print(f'  {s}: {c} ({c/total*100:.1f}%)')
print()

print('=== IDENTIFIED INJECTOR TYPES ===')
for name, count in match_counter.most_common(20):
    pct = count / total * 100
    print(f'  {count:>4} jobs ({pct:>4.1f}%) | {name}')

print()
print('=== UNMATCHED FINGERPRINTS (top 15) ===')
for (r, f, p, c), count in unmatched_fingerprints.most_common(15):
    print(f'  R:{r}ohm  F:{f}ml  P:{p}psi  Cyl:{c}  -> {count} jobs')
