"""
Build a per-injector CSV database from a directory of bench-test invoices.

For each injector position in each job, extracts: resistance, before/after flow
(10-second open + 60-second pulsed), leak pass/fail, test pressure, and feed type.
Job IDs are MD5-hashed from the source filename so the CSV contains no customer-
identifiable data. Also runs fingerprint clustering on resistance/flow/pressure
to surface the most common injector profiles in the dataset.

Output: injector_database.csv in the cwd.
"""
import openpyxl
import os
import re
import csv
import statistics
from collections import Counter, defaultdict

INVOICES = [f for f in os.listdir('.') if f.endswith('.xlsx') and 'Send In' not in f and 'Injector Report' not in f and 'Injector Invoice' not in f and 'Injector Air' not in f and 'Injector OLD' not in f]

# Per-injector records
records = []

for fname in INVOICES:
    year_match = re.search(r'(\d{2})(\d{2})(\d{2})', fname)
    year = None
    month = None
    if year_match:
        d = year_match.group(0)
        month = d[0:2]
        yy = d[4:6]
        if yy in ('22', '23', '24', '25', '26'):
            year = '20' + yy

    # Anonymous job ID = filename hash
    import hashlib
    job_id = hashlib.md5(fname.encode()).hexdigest()[:10]

    try:
        wb = openpyxl.load_workbook(fname, data_only=True)
        ws = wb.active
        rows = list(ws.iter_rows(values_only=True))

        feed_type = None
        test_pressure = None
        resistances = []
        before_open = []
        before_pulsed = []
        after_open = []
        after_pulsed = []
        before_leaks = []
        after_leaks = []

        section = None
        for row in rows:
            if not row:
                continue

            # Find feed type
            for i, cell in enumerate(row):
                if cell and 'Top Feed' in str(cell):
                    for j in range(i+1, min(i+3, len(row))):
                        if row[j] and 'x' in str(row[j]).lower():
                            feed_type = 'top'
                            break
                if cell and 'Side Feed' in str(cell) and feed_type != 'top':
                    for j in range(i+1, min(i+3, len(row))):
                        if row[j] and 'x' in str(row[j]).lower():
                            feed_type = 'side'
                            break

            # Test pressure - look for "Test Pressure" anywhere in row
            for i, cell in enumerate(row):
                if cell and 'Test Pressure' in str(cell):
                    # Find numeric value in remaining cells
                    for nxt in row[i+1:]:
                        if isinstance(nxt, (int, float)) and 20 < nxt < 250:
                            test_pressure = nxt
                            break

            cell0 = str(row[0]) if row[0] else ''
            if 'CONTINUITY' in cell0 or 'RESISTANCE' in cell0:
                section = 'resistance'
                continue
            if '10 SECOND OPEN' in cell0 and 'BEFORE' in cell0:
                section = 'before_open'
                continue
            if '60 SECOND PULSED' in cell0 and 'BEFORE' in cell0:
                section = 'before_pulsed'
                continue
            if 'LEAK TEST BEFORE' in cell0:
                section = 'before_leak'
                continue
            if '10 SECOND OPEN' in cell0 and 'AFTER' in cell0:
                section = 'after_open'
                continue
            if '60 SECOND PULSED' in cell0 and 'AFTER' in cell0:
                section = 'after_pulsed'
                continue
            if 'LEAK TEST AFTER' in cell0:
                section = 'after_leak'
                continue

            if cell0.startswith('INJ '):
                continue

            if section in ('resistance', 'before_open', 'after_open', 'before_pulsed', 'after_pulsed'):
                values = [v for v in row if isinstance(v, (int, float)) and v > 0 and v < 200]
                if values and len(values) >= 2:
                    if section == 'resistance':
                        resistances = values
                    elif section == 'before_open':
                        before_open = values
                    elif section == 'after_open':
                        after_open = values
                    elif section == 'before_pulsed':
                        before_pulsed = values
                    elif section == 'after_pulsed':
                        after_pulsed = values

            if section == 'before_leak':
                pf = [str(v).upper() for v in row if v and str(v).upper() in ('P', 'F', 'PASS', 'FAIL')]
                if pf:
                    before_leaks = pf
            if section == 'after_leak':
                pf = [str(v).upper() for v in row if v and str(v).upper() in ('P', 'F', 'PASS', 'FAIL')]
                if pf:
                    after_leaks = pf

        if not resistances or not before_open:
            continue

        # Build per-injector records (one row per injector position in this job)
        n = max(len(resistances), len(before_open), len(after_open), len(before_pulsed), len(after_pulsed))
        for i in range(n):
            rec = {
                'job_id': job_id,
                'year': year,
                'month': month,
                'position': i + 1,
                'feed_type': feed_type or 'unknown',
                'test_pressure': test_pressure,
                'resistance': resistances[i] if i < len(resistances) else None,
                'before_open_ml': before_open[i] if i < len(before_open) else None,
                'before_pulsed_ml': before_pulsed[i] if i < len(before_pulsed) else None,
                'after_open_ml': after_open[i] if i < len(after_open) else None,
                'after_pulsed_ml': after_pulsed[i] if i < len(after_pulsed) else None,
                'before_leak': before_leaks[i] if i < len(before_leaks) else None,
                'after_leak': after_leaks[i] if i < len(after_leaks) else None,
                'job_injector_count': n,
            }

            # Compute improvement
            if rec['before_open_ml'] and rec['after_open_ml']:
                rec['improvement_pct'] = round((rec['after_open_ml'] - rec['before_open_ml']) / rec['before_open_ml'] * 100, 2)
            else:
                rec['improvement_pct'] = None

            # Classify pressure type
            if test_pressure:
                if test_pressure >= 80:
                    rec['fuel_system'] = 'GDI_or_high_pressure'
                else:
                    rec['fuel_system'] = 'MPFI_standard'
            else:
                rec['fuel_system'] = 'unknown'

            records.append(rec)

    except Exception:
        pass

# Save to CSV
output_csv = 'injector_database.csv'
fieldnames = ['job_id', 'year', 'month', 'position', 'feed_type', 'fuel_system', 'test_pressure',
              'resistance', 'before_open_ml', 'before_pulsed_ml', 'after_open_ml', 'after_pulsed_ml',
              'before_leak', 'after_leak', 'improvement_pct', 'job_injector_count']
with open(output_csv, 'w', newline='') as f:
    w = csv.DictWriter(f, fieldnames=fieldnames)
    w.writeheader()
    w.writerows(records)

print(f'Built database: {output_csv}')
print(f'Total injector records: {len(records)}')
print()

# === ANALYSIS ===
print('=== TEST PRESSURE DISTRIBUTION ===')
pressure_counter = Counter(r['test_pressure'] for r in records if r['test_pressure'])
unknown_pressure = sum(1 for r in records if not r['test_pressure'])
for p, c in sorted(pressure_counter.items()):
    print(f'  {p:>6.0f} psi: {c} injectors')
print(f'  unknown: {unknown_pressure} injectors')
print()

# === GDI vs MPFI ===
print('=== FUEL SYSTEM (GDI vs MPFI by test pressure) ===')
fs_counter = Counter(r['fuel_system'] for r in records)
for k, v in fs_counter.most_common():
    pct = v / len(records) * 100
    print(f'  {k}: {v} injectors ({pct:.1f}%)')
print()

# === GDI-specific stats ===
gdi_records = [r for r in records if r['fuel_system'] == 'GDI_or_high_pressure']
mpfi_records = [r for r in records if r['fuel_system'] == 'MPFI_standard']

print(f'=== GDI INJECTORS ANALYSIS ({len(gdi_records)} samples) ===')
if gdi_records:
    gdi_jobs = set(r['job_id'] for r in gdi_records)
    print(f'  GDI jobs (unique): {len(gdi_jobs)}')
    res = [r['resistance'] for r in gdi_records if r['resistance']]
    if res:
        print(f'  Resistance: avg {statistics.mean(res):.2f} ohms, range {min(res):.1f}-{max(res):.1f}')
    flows_b = [r['before_open_ml'] for r in gdi_records if r['before_open_ml']]
    if flows_b:
        print(f'  Before flow (10s open): avg {statistics.mean(flows_b):.1f} ml, range {min(flows_b):.0f}-{max(flows_b):.0f}')
    flows_a = [r['after_open_ml'] for r in gdi_records if r['after_open_ml']]
    if flows_a:
        print(f'  After flow (10s open):  avg {statistics.mean(flows_a):.1f} ml, range {min(flows_a):.0f}-{max(flows_a):.0f}')
    imps = [r['improvement_pct'] for r in gdi_records if r['improvement_pct'] is not None]
    if imps:
        print(f'  Average improvement: {statistics.mean(imps):.2f}%')
    leak_b = Counter(r['before_leak'] for r in gdi_records if r['before_leak'])
    leak_a = Counter(r['after_leak'] for r in gdi_records if r['after_leak'])
    print(f'  Leak before: {dict(leak_b)}')
    print(f'  Leak after:  {dict(leak_a)}')
print()

print(f'=== MPFI INJECTORS ANALYSIS ({len(mpfi_records)} samples) ===')
if mpfi_records:
    mpfi_jobs = set(r['job_id'] for r in mpfi_records)
    print(f'  MPFI jobs (unique): {len(mpfi_jobs)}')
    res = [r['resistance'] for r in mpfi_records if r['resistance']]
    if res:
        print(f'  Resistance: avg {statistics.mean(res):.2f} ohms, range {min(res):.1f}-{max(res):.1f}')
    flows_b = [r['before_open_ml'] for r in mpfi_records if r['before_open_ml']]
    if flows_b:
        print(f'  Before flow (10s open): avg {statistics.mean(flows_b):.1f} ml, range {min(flows_b):.0f}-{max(flows_b):.0f}')
    imps = [r['improvement_pct'] for r in mpfi_records if r['improvement_pct'] is not None]
    if imps:
        print(f'  Average improvement: {statistics.mean(imps):.2f}%')
print()

# === FINGERPRINT-BASED GROUPING (find injectors that are "the same model") ===
# Same resistance bucket + same flow bucket + same test pressure = probably same injector model
print('=== INJECTOR FINGERPRINTS (same R + flow + pressure) ===')

def fingerprint(r):
    if not r['resistance'] or not r['before_open_ml']:
        return None
    # Bucket resistance to nearest 0.5 ohm, flow to nearest 5ml
    res_b = round(r['resistance'] * 2) / 2
    flow_b = round(r['before_open_ml'] / 5) * 5
    pressure = r['test_pressure'] if r['test_pressure'] else 'unk'
    return (res_b, flow_b, pressure)

fingerprints = Counter()
fingerprint_examples = defaultdict(list)
for r in records:
    fp = fingerprint(r)
    if fp:
        fingerprints[fp] += 1
        if len(fingerprint_examples[fp]) < 3:
            fingerprint_examples[fp].append(r['job_id'])

print(f'  Total unique fingerprints: {len(fingerprints)}')
print()
print('  Top 20 most common fingerprints (R ohms / flow ml / pressure psi):')
print(f'  {"Resistance":>10} | {"Flow":>6} | {"PSI":>6} | {"Count":>6} | Likely identity')
print('  ' + '-' * 70)
for (res, flow, pressure), count in fingerprints.most_common(20):
    pres_str = f'{pressure:.0f}' if isinstance(pressure, (int, float)) else 'unk'
    # Best guess at identity
    guess = ''
    if pressure and pressure >= 80:
        guess = 'GDI injector'
    elif res < 4:
        guess = 'low-Z performance/aftermarket'
    elif res < 11:
        guess = 'medium-Z (some marine/diesel)'
    elif 11 <= res <= 16 and flow < 30:
        guess = 'small MPFI (motorcycle/economy)'
    elif 11 <= res <= 16 and 30 <= flow < 60:
        guess = 'standard MPFI (most cars)'
    elif 11 <= res <= 16 and 60 <= flow < 100:
        guess = 'large MPFI (V8/marine)'
    elif 11 <= res <= 16 and flow >= 100:
        guess = 'high-flow MPFI (marine outboard/big block)'
    print(f'  {res:>9.1f} ohm | {flow:>5.0f}ml | {pres_str:>5}psi | {count:>6} | {guess}')

print()
print(f'CSV saved: {os.path.abspath(output_csv)}')
print('You can open it in Excel or query it for ongoing analysis.')
