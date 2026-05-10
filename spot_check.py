"""
Improved spot check with twin-engine awareness.
8-cyl jobs with consistent internal data = likely twin 4-cyls = CDH210 candidates.
8-cyl jobs with high variance = mixed engines, not pure CDH210.
"""
import openpyxl
import os
import re
import statistics


INVOICES = [f for f in os.listdir('.') if f.endswith('.xlsx') and 'Send In' not in f and 'Injector Report' not in f and 'Injector Invoice' not in f and 'Injector Air' not in f and 'Injector OLD' not in f]


def detect_markers(rows):
    markers = set()
    has_fuel = False
    has_air = False
    for row in rows:
        for cell in row:
            if not cell:
                continue
            s = str(cell).strip().lower()
            if re.match(r'^fuel \d+$', s):
                has_fuel = True
            if re.match(r'^air \d+$', s):
                has_air = True
            if 'hpdi' in s:
                markers.add('hpdi')
    if has_fuel and has_air:
        markers.add('optimax')
    return markers


def extract_customer(rows):
    for row in rows:
        for i, cell in enumerate(row):
            if cell and str(cell).strip().lower() in ('customer', 'customer:'):
                for nxt in row[i+1:]:
                    if nxt and str(nxt).strip():
                        return str(nxt).strip()
    return ''


def assess_consistency(resistances, flows):
    """Returns 'uniform', 'split-half', or 'mixed' based on internal patterns."""
    if not resistances or not flows:
        return 'unknown'

    n = len(flows)

    flow_range = max(flows) - min(flows)
    flow_avg = statistics.mean(flows)
    flow_pct = (flow_range / flow_avg * 100) if flow_avg > 0 else 0

    res_range = max(resistances) - min(resistances)

    if n in (8, 12, 16):
        # Twin engine check: split into halves
        half = n // 2
        first_flows = flows[:half]
        second_flows = flows[half:]
        first_avg = statistics.mean(first_flows) if first_flows else 0
        second_avg = statistics.mean(second_flows) if second_flows else 0
        between_halves_diff = abs(first_avg - second_avg)
        within_half_max = max(
            max(first_flows) - min(first_flows) if first_flows else 0,
            max(second_flows) - min(second_flows) if second_flows else 0
        )

        first_res = resistances[:half] if half <= len(resistances) else resistances[:half]
        second_res = resistances[half:] if half <= len(resistances) else []
        first_res_avg = statistics.mean(first_res) if first_res else 0
        second_res_avg = statistics.mean(second_res) if second_res else 0
        between_halves_res_diff = abs(first_res_avg - second_res_avg)

        if flow_pct < 15 and res_range < 1.5:
            return 'uniform (single engine type, possibly twin same model)'
        elif between_halves_diff < flow_avg * 0.10 and between_halves_res_diff < 1.0:
            return 'split-half-similar (twin engines of same/similar type)'
        elif between_halves_diff > flow_avg * 0.20 or between_halves_res_diff > 2.0:
            return 'split-half-different (twin engines of different types)'
        else:
            return 'mixed (variable internal data)'

    return 'single set'


def main():
    matched_jobs = []

    for fname in INVOICES:
        try:
            wb = openpyxl.load_workbook(fname, data_only=True)
            ws = wb.active
            rows = list(ws.iter_rows(values_only=True))
            markers = detect_markers(rows)

            if 'optimax' in markers or 'hpdi' in markers:
                continue

            test_pressure = None
            resistances = []
            before_open = []

            section = None
            for row in rows:
                if not row:
                    continue
                for i, cell in enumerate(row):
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
                if '60 SECOND' in cell0 or 'PULSED' in cell0 or 'LEAK' in cell0:
                    section = 'skip'
                    continue
                if '10 SECOND OPEN' in cell0 and 'AFTER' in cell0:
                    section = 'skip'
                    continue
                if cell0.startswith(('INJ ', 'P1', 'S1', 'Fuel ', 'Air ')):
                    continue
                if section in ('resistance', 'before_open'):
                    values = [v for v in row if isinstance(v, (int, float)) and 0 < v < 200]
                    if len(values) >= 2:
                        if section == 'resistance':
                            resistances = values
                        elif section == 'before_open':
                            before_open = values

            if not resistances or not before_open:
                continue

            avg_r = sum(resistances) / len(resistances)
            avg_f = sum(before_open) / len(before_open)
            count = len(before_open)

            r_low, r_high = 11.0, 16.5
            flow_low, flow_high = 33, 44
            p_low, p_high = 38, 50
            valid_counts = [4, 8, 12, 16]

            if not (r_low <= avg_r <= r_high):
                continue
            if not (flow_low <= avg_f <= flow_high):
                continue
            if test_pressure and not (p_low <= test_pressure <= p_high):
                continue
            if count not in valid_counts:
                continue

            consistency = assess_consistency(resistances, before_open)
            customer = extract_customer(rows)

            matched_jobs.append({
                'file': fname,
                'customer': customer[:50],
                'count': count,
                'avg_r': round(avg_r, 1),
                'avg_f': round(avg_f, 1),
                'consistency': consistency,
            })
        except Exception:
            pass

    # Categorize
    cdh210_high_confidence = []  # 4-cyl single set
    cdh210_likely = []  # 8-cyl uniform/split-half-similar (twin 4-cyls)
    not_cdh210 = []  # 16-cyl, mixed-half, etc.

    for job in matched_jobs:
        if job['count'] == 4:
            cdh210_high_confidence.append(job)
        elif job['count'] == 8:
            if 'uniform' in job['consistency'] or 'split-half-similar' in job['consistency']:
                cdh210_likely.append(job)
            else:
                not_cdh210.append(job)
        elif job['count'] == 12:
            # Could be twin V6 (NOT CDH210) per user guidance
            not_cdh210.append(job)
        elif job['count'] == 16:
            # Twin V8 per user guidance, NOT CDH210
            not_cdh210.append(job)
        else:
            not_cdh210.append(job)

    print(f'Total fingerprint-matched jobs: {len(matched_jobs)}')
    print()
    print(f'High-confidence CDH210 (4-cyl single set): {len(cdh210_high_confidence)}')
    print(f'Likely CDH210 (8-cyl twin engines, consistent data): {len(cdh210_likely)}')
    print(f'NOT CDH210 (mixed, 12-cyl, 16-cyl): {len(not_cdh210)}')
    print()
    print(f'Realistic CDH210 family count: {len(cdh210_high_confidence) + len(cdh210_likely)}')
    print()

    print('=== HIGH CONFIDENCE (4-cyl) ===')
    for job in cdh210_high_confidence[:15]:
        print(f'  {job["file"][:40]:<40} R={job["avg_r"]:>4} F={job["avg_f"]:>4} Customer: "{job["customer"]}"')
    if len(cdh210_high_confidence) > 15:
        print(f'  ... and {len(cdh210_high_confidence) - 15} more')
    print()

    print('=== LIKELY CDH210 (8-cyl twin, consistent) ===')
    for job in cdh210_likely:
        print(f'  {job["file"][:40]:<40} R={job["avg_r"]:>4} F={job["avg_f"]:>4} | {job["consistency"]} | Customer: "{job["customer"]}"')
    print()

    print('=== NOT CDH210 (mixed/twin V8/etc.) ===')
    for job in not_cdh210:
        print(f'  {job["file"][:40]:<40} count={job["count"]:>2} R={job["avg_r"]:>4} F={job["avg_f"]:>4} | {job["consistency"]} | Customer: "{job["customer"]}"')


if __name__ == '__main__':
    main()
