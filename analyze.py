"""
Aggregate statistics across all bench-test invoice files in the working directory.

Reads every .xlsx invoice in the cwd (excluding shipping labels and report templates),
parses the structured sections (resistance, before/after flow, leak tests), and
prints distribution stats: flow improvement, set-level imbalance, leak failure rates,
year-over-year trends.
"""
import openpyxl
import os
import re
import statistics
from collections import Counter, defaultdict

INVOICES = [f for f in os.listdir('.') if f.endswith('.xlsx') and 'Send In' not in f and 'Injector Report' not in f and 'Invoice.xlsx' not in f]
print(f'Processing {len(INVOICES)} invoice files...')

all_resistances = []
all_before_open = []
all_after_open = []
all_before_pulsed = []
all_after_pulsed = []
all_before_leaks = Counter()
all_after_leaks = Counter()
files_processed = 0
files_failed = 0
injectors_per_set = []
flow_improvements = []
imbalance_before = []
imbalance_after = []
year_buckets = Counter()
year_set_count = Counter()

# Per-year aggregates
per_year_improvements = defaultdict(list)
per_year_imbalance_before = defaultdict(list)

for fname in INVOICES:
    # Parse year from filename
    year_match = re.search(r'(\d{2})(\d{2})(\d{2})', fname)
    year = None
    if year_match:
        # Try to figure out which 2 digits is the year - last position usually
        # Format is MMDDYY typically
        digits = year_match.group(0)
        year = '20' + digits[4:6]
        if year not in ('2022', '2023', '2024', '2025', '2026'):
            year = None

    try:
        wb = openpyxl.load_workbook(fname, data_only=True)
        ws = wb.active
        rows = list(ws.iter_rows(values_only=True))

        section = None
        before_open_set = []
        after_open_set = []

        for row in rows:
            if not row or not row[0]:
                continue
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

            if cell0.startswith(('INJ ', 'P1', 'S1', 'Fuel ', 'Air ')):
                continue

            if section in ('resistance', 'before_open', 'after_open', 'before_pulsed', 'after_pulsed'):
                values = [v for v in row if isinstance(v, (int, float)) and v > 0 and v < 200]
                if values and len(values) >= 2:
                    if section == 'resistance':
                        all_resistances.extend(values)
                    elif section == 'before_open':
                        all_before_open.extend(values)
                        before_open_set = values
                    elif section == 'after_open':
                        all_after_open.extend(values)
                        after_open_set = values
                    elif section == 'before_pulsed':
                        all_before_pulsed.extend(values)
                    elif section == 'after_pulsed':
                        all_after_pulsed.extend(values)

            if section == 'before_leak':
                pf = [str(v).upper() for v in row if v and str(v).upper() in ('P', 'F', 'PASS', 'FAIL')]
                all_before_leaks.update(pf)
            if section == 'after_leak':
                pf = [str(v).upper() for v in row if v and str(v).upper() in ('P', 'F', 'PASS', 'FAIL')]
                all_after_leaks.update(pf)

        if before_open_set and after_open_set and len(before_open_set) == len(after_open_set):
            injectors_per_set.append(len(before_open_set))
            if year:
                year_set_count[year] += 1
            for b, a in zip(before_open_set, after_open_set):
                if b > 0:
                    pct = (a - b) / b * 100
                    flow_improvements.append(pct)
                    if year:
                        per_year_improvements[year].append(pct)
            if len(before_open_set) >= 2:
                avg_b = sum(before_open_set) / len(before_open_set)
                avg_a = sum(after_open_set) / len(after_open_set)
                if avg_b > 0 and avg_a > 0:
                    max_dev_b = max(abs(v - avg_b) / avg_b * 100 for v in before_open_set)
                    max_dev_a = max(abs(v - avg_a) / avg_a * 100 for v in after_open_set)
                    imbalance_before.append(max_dev_b)
                    imbalance_after.append(max_dev_a)
                    if year:
                        per_year_imbalance_before[year].append(max_dev_b)

        if year:
            year_buckets[year] += 1
        files_processed += 1
    except Exception:
        files_failed += 1

print(f'Successfully processed: {files_processed}')
print(f'Failed to parse: {files_failed}')
print()

print('=== INJECTOR DATA AGGREGATE ===')
print(f'Total invoice files analyzed: {files_processed}')
print(f'Total individual injectors flow-tested: {len(all_before_open)}')
print(f'Total resistance readings: {len(all_resistances)}')
print()
print('FILES BY YEAR:')
for y in sorted(year_buckets.keys()):
    print(f'  {y}: {year_buckets[y]} jobs')
print()

if all_before_open:
    print('FLOW (10-second open test) ml:')
    print(f'  Before cleaning: avg={statistics.mean(all_before_open):.1f}, median={statistics.median(all_before_open):.1f}, stdev={statistics.stdev(all_before_open):.1f}')
    print(f'  After cleaning:  avg={statistics.mean(all_after_open):.1f}, median={statistics.median(all_after_open):.1f}, stdev={statistics.stdev(all_after_open):.1f}')
    print()

if all_before_pulsed:
    print('FLOW (60-second pulsed test) ml:')
    print(f'  Before cleaning: avg={statistics.mean(all_before_pulsed):.1f}, median={statistics.median(all_before_pulsed):.1f}')
    print(f'  After cleaning:  avg={statistics.mean(all_after_pulsed):.1f}, median={statistics.median(all_after_pulsed):.1f}')
    print()

if all_resistances:
    print('RESISTANCE (ohms):')
    print(f'  Avg: {statistics.mean(all_resistances):.2f}, median: {statistics.median(all_resistances):.2f}')
    print(f'  Range: {min(all_resistances):.1f} - {max(all_resistances):.1f}')
    # Anomalous readings (likely failed injectors)
    anomalous = [r for r in all_resistances if r < 5 or r > 25]
    print(f'  Out-of-spec readings (<5 or >25 ohms): {len(anomalous)} ({len(anomalous)/len(all_resistances)*100:.1f}%)')
    print()

print('LEAK TESTS:')
total_before = sum(all_before_leaks.values())
total_after = sum(all_after_leaks.values())
fail_before = all_before_leaks.get('F', 0) + all_before_leaks.get('FAIL', 0)
fail_after = all_after_leaks.get('F', 0) + all_after_leaks.get('FAIL', 0)
print(f'  Before cleaning: {total_before} total tests, {fail_before} failed ({fail_before/total_before*100 if total_before else 0:.1f}%)')
print(f'  After cleaning:  {total_after} total tests, {fail_after} failed ({fail_after/total_after*100 if total_after else 0:.1f}%)')
print()

print(f'SET SIZES (injectors per job): {Counter(injectors_per_set).most_common(10)}')
print()

print('PER-INJECTOR FLOW IMPROVEMENT %:')
if flow_improvements:
    print(f'  Average improvement: {statistics.mean(flow_improvements):.2f}%')
    print(f'  Median improvement: {statistics.median(flow_improvements):.2f}%')
    very_dirty = sum(1 for x in flow_improvements if x > 5)
    moderately_dirty = sum(1 for x in flow_improvements if 1 < x <= 5)
    barely_changed = sum(1 for x in flow_improvements if -1 <= x <= 1)
    decreased = sum(1 for x in flow_improvements if x < -1)
    total = len(flow_improvements)
    print(f'  Distribution of {total} per-injector improvements:')
    print(f'    Significantly improved (>5%): {very_dirty} ({very_dirty/total*100:.1f}%)')
    print(f'    Moderately improved (1-5%): {moderately_dirty} ({moderately_dirty/total*100:.1f}%)')
    print(f'    Within margin (-1% to 1%): {barely_changed} ({barely_changed/total*100:.1f}%)')
    print(f'    Decreased (<-1%): {decreased} ({decreased/total*100:.1f}%)')
print()

print('SET-LEVEL IMBALANCE (max deviation from set average):')
if imbalance_before:
    print(f'  Before cleaning: avg={statistics.mean(imbalance_before):.2f}%, median={statistics.median(imbalance_before):.2f}%')
    print(f'  After cleaning:  avg={statistics.mean(imbalance_after):.2f}%, median={statistics.median(imbalance_after):.2f}%')
    out_5_b = sum(1 for x in imbalance_before if x > 5)
    out_5_a = sum(1 for x in imbalance_after if x > 5)
    out_10_b = sum(1 for x in imbalance_before if x > 10)
    out_10_a = sum(1 for x in imbalance_after if x > 10)
    print(f'  Sets >5% imbalance before: {out_5_b}/{len(imbalance_before)} ({out_5_b/len(imbalance_before)*100:.1f}%)')
    print(f'  Sets >5% imbalance after:  {out_5_a}/{len(imbalance_after)} ({out_5_a/len(imbalance_after)*100:.1f}%)')
    print(f'  Sets >10% imbalance before: {out_10_b}/{len(imbalance_before)} ({out_10_b/len(imbalance_before)*100:.1f}%)')
    print(f'  Sets >10% imbalance after:  {out_10_a}/{len(imbalance_after)} ({out_10_a/len(imbalance_after)*100:.1f}%)')

print()
print('=== YEAR-OVER-YEAR TRENDS ===')
for y in sorted(per_year_improvements.keys()):
    imps = per_year_improvements[y]
    imbs = per_year_imbalance_before.get(y, [])
    if imps:
        line = f'  {y}: {len(imps)} injectors, avg improvement={statistics.mean(imps):.2f}%'
        if imbs:
            line += f', avg imbalance before={statistics.mean(imbs):.2f}%'
        print(line)
