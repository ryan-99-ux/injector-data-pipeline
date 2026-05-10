# Injector Data Pipeline

Python data analysis pipeline for fuel injector bench-test records. Built to support a real-world fuel injector cleaning service ([South Shore Injector](https://southshoreinjector.com)) where bench-test results were captured per job in Excel templates with no centralized database.

The pipeline parses ~300 unstructured Excel invoices, extracts ~2,000 individual injector measurements, and produces aggregate statistics, a clean per-injector database, and a fingerprint-matched part identification system.

## What it does

```
.xlsx invoices  ->  build_db.py  ->  injector_database.csv
                                          |
                +-------------------------+
                |
            analyze.py             match.py            spot_check.py
        (aggregate stats)    (part-family matching)  (validation, twin-engine logic)
```

## Scripts

### `analyze.py`
Reads every invoice in the working directory and prints aggregate statistics across the whole dataset:
- Flow improvement distribution (per-injector and set-level)
- Set imbalance before/after cleaning (max deviation from set average)
- Leak failure rates before/after
- Year-over-year trends
- Resistance distribution and out-of-spec readings

### `build_db.py`
ETL pipeline that produces `injector_database.csv`, one row per injector position per job. Each row includes resistance, before/after flow (10-second open + 60-second pulsed), leak pass/fail, test pressure, computed improvement percentage, and an MD5-hashed job ID (no customer-identifiable data leaves the source files).

Also runs a fingerprint-clustering pass to surface the most common (resistance, flow, pressure) profiles in the dataset.

### `match.py`
Fingerprint matcher that assigns each job to a known injector family using a reference table.

Each reference entry describes a part family by its resistance window, flow window, test-pressure window, valid cylinder counts, and (for special cases) required markers in the invoice text. Marker detection handles edge cases like Mercury Optimax (paired Fuel/Air injectors per cylinder) and Yamaha HPDI (which requires color-coded flow rating markers).

The matcher prefers specific OEM identifications over twin-engine guesses over generic category fallbacks, and surfaces the top unmatched fingerprints so the reference table can be expanded over time.

### `spot_check.py`
Validation layer with twin-engine awareness. The naive approach assumed an 8-cylinder job equals a single V8, but most marine outboard work involves twin engines — so an 8-cylinder job is often a pair of 4-cylinder outboards.

This script splits multi-engine jobs into halves, compares within-half consistency vs between-half differences, and classifies each job as `uniform`, `split-half-similar`, `split-half-different`, or `mixed`. This catches a class of false positives where similar-spec parts from different engines were getting grouped together as if they were the same OEM family.

## How to run

Drop the scripts into a directory containing your `.xlsx` invoice files, then:

```bash
python build_db.py     # generates injector_database.csv
python analyze.py      # prints aggregate stats
python match.py        # identifies part families
python spot_check.py   # validates matches with twin-engine awareness
```

Requires Python 3.8+ and `openpyxl`:

```bash
pip install openpyxl
```

(The included `requirements.txt` covers it.)

## Expected invoice structure

The parsers assume an Excel template with section headers in column A. Recognized sections:
- `CONTINUITY` or `RESISTANCE` -> ohmic readings
- `10 SECOND OPEN BEFORE/AFTER` -> open-flow ml readings
- `60 SECOND PULSED BEFORE/AFTER` -> pulsed-flow ml readings
- `LEAK TEST BEFORE/AFTER` -> P/F or PASS/FAIL strings

Rows starting with `INJ `, `P1`, `S1`, `Fuel `, or `Air ` are treated as labels and skipped during numeric extraction.

## Privacy

No customer-identifiable data ships with these scripts. The invoice files themselves are not included in this repository. Job IDs in the generated CSV are MD5 hashes of the source filenames, so the database can be analyzed and shared without exposing customer information.

## Notes

This pipeline was built incrementally as the underlying invoice data was discovered to be messier than expected:
- Initial counts of part-family matches were inflated until the spot-check pass identified false positives from twin-engine jobs and similar-spec parts (e.g. Yamaha CDH210 vs Honda BF / Tohatsu MFS share electrical and flow specs)
- The aggregate stats from `analyze.py` are derived from raw flow numbers and are reliable; the per-family identification in `match.py` is fingerprint-based rather than verified, and is treated as a directional signal rather than a definitive count

The reference table is intended to grow over time as more parts are positively identified through engine-make/model capture on future invoices.
