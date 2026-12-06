# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl"]
# ///
"""Audit scraper run folders before a district delivery.

The audit answers three questions:

  1. Did Chromium crash or the network drop in any strip/taluka log?
  2. Is a checkpoint (`_partial.xlsx` / `.prev.xlsx`) richer than the final
     workbook, or is the final workbook missing/empty?
  3. Does a city-rescrape workbook exist whose places never made it into the
     district master?

It prints a per-district report plus an exact `run_talukas_5q.py` command that
re-runs only the damaged units at the safe 4-worker default.

Usage:
    python audit_run_health.py --run-dir nandurbar_strips_20261205
    python audit_run_health.py --district nandurbar
    python audit_run_health.py --all
    python audit_run_health.py --all --json audit.json
"""

from __future__ import annotations

import argparse
import json
import re
import shlex
import sys
from collections import Counter
from pathlib import Path

from merge_district_delivery import (ROOT, discover_run_dir, has_phone_signal,
                                     place_id, read_sheet, run_units)

LOG_PATTERNS = {
    'page_crashed': 'Page crashed',
    'target_crashed': 'Target crashed',
    'target_closed': 'TargetClosed',
    # Only a failed Maps search means a cell was actually lost. The startup
    # connectivity probe (https://www.google.com/) disconnects on a flaky
    # link but the runner retries and the workbook still finishes, so those
    # are reported separately as `startup_disconnect`.
    'internet_disconnected': 'ERR_INTERNET_DISCONNECTED at https://www.google.com/maps',
    'name_not_resolved': 'ERR_NAME_NOT_RESOLVED at https://www.google.com/maps',
    'startup_disconnect': 'ERR_INTERNET_DISCONNECTED at https://www.google.com/',
    'timeout': 'Timeout',
}
CRASH_KEYS = ('page_crashed', 'target_crashed', 'target_closed')
NETWORK_KEYS = ('internet_disconnected', 'name_not_resolved')


def workbook_rows(path: Path | None) -> int | None:
    """Data rows in the `shops` sheet, or None when the file is absent."""
    if path is None or not path.exists():
        return None
    try:
        import openpyxl
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        try:
            ws = wb['shops'] if 'shops' in wb.sheetnames else wb.worksheets[0]
            return max(0, (ws.max_row or 1) - 1)
        finally:
            wb.close()
    except Exception:
        return None


def log_counts(log_dir: Path) -> tuple[Counter, dict[str, Counter]]:
    total: Counter = Counter()
    per_unit: dict[str, Counter] = {}
    if not log_dir.is_dir():
        return total, per_unit
    for path in sorted(log_dir.glob('*.log')):
        try:
            text = path.read_text(encoding='utf-8', errors='replace')
        except OSError:
            continue
        counts: Counter = Counter()
        for key, needle in LOG_PATTERNS.items():
            if key in ('internet_disconnected', 'name_not_resolved',
                       'startup_disconnect'):
                continue
            count = text.count(needle)
            if count:
                counts[key] = count
                total[key] += count
        maps_drops = text.count(LOG_PATTERNS['internet_disconnected'])
        maps_dns = text.count(LOG_PATTERNS['name_not_resolved'])
        all_drops = text.count('ERR_INTERNET_DISCONNECTED')
        all_dns = text.count('ERR_NAME_NOT_RESOLVED')
        if maps_drops:
            counts['internet_disconnected'] = maps_drops
            total['internet_disconnected'] += maps_drops
        if maps_dns:
            counts['name_not_resolved'] = maps_dns
            total['name_not_resolved'] += maps_dns
        if all_drops > maps_drops:
            counts['startup_disconnect'] = all_drops - maps_drops
            total['startup_disconnect'] += all_drops - maps_drops
        if all_dns > maps_dns:
            counts['startup_disconnect'] += all_dns - maps_dns
            total['startup_disconnect'] += all_dns - maps_dns
        if counts:
            per_unit[path.stem] = counts
    return total, per_unit


def detect_kind(run_dir: Path) -> tuple[str, str]:
    name = run_dir.name.lower()
    match = re.match(r'(.+?)_(strips|talukas)_', name)
    if match:
        return match.group(1), match.group(2)
    return name.split('_')[0], 'strips'


def scan_run(run_dir: Path, timeout_warn: int = 10) -> dict:
    district, kind = detect_kind(run_dir)
    units = run_units(run_dir)
    log_total, log_per_unit = log_counts(run_dir / '_logs')

    rows: dict[str, dict] = {}
    must_rerun: list[str] = []
    zero_rows: list[str] = []
    timeout_heavy: list[str] = []
    for unit, kinds in sorted(units.items()):
        final = workbook_rows(kinds.get('final'))
        partial = workbook_rows(kinds.get('partial'))
        prev = workbook_rows(kinds.get('prev'))
        logs = log_per_unit.get(unit, Counter())
        crashes = sum(logs.get(k, 0) for k in CRASH_KEYS)
        network = sum(logs.get(k, 0) for k in NETWORK_KEYS)
        timeouts = logs.get('timeout', 0)

        reasons: list[str] = []
        if final is None:
            reasons.append('final missing')
        elif final == 0:
            zero_rows.append(unit)
            reasons.append('final has 0 shops')
        if partial is not None and final is not None and partial > final:
            reasons.append(f'partial {partial} > final {final}')
        if partial is not None and final is None:
            reasons.append(f'partial checkpoint {partial} rows')
        if prev is not None and final is not None and prev > final:
            reasons.append(f'prev {prev} > final {final}')
        if crashes:
            reasons.append(f'{crashes} crash(es)')
        if network:
            reasons.append(f'{network} network error(s)')
        if timeouts >= timeout_warn:
            timeout_heavy.append(unit)
            reasons.append(f'{timeouts} timeout(s)')

        if (crashes or network or partial is not None and (final is None
                                                           or partial > final)
                or prev is not None and (final is None or prev > final)):
            must_rerun.append(unit)
        elif final == 0 and (partial or prev):
            must_rerun.append(unit)

        rows[unit] = {
            'final': final,
            'partial': partial,
            'prev': prev,
            'crashes': crashes,
            'network': network,
            'timeouts': timeouts,
            'reasons': reasons,
        }

    return {
        'run_dir': str(run_dir),
        'district': district,
        'kind': kind,
        'units': rows,
        'log_total': {key: int(log_total.get(key, 0))
                      for key in LOG_PATTERNS},
        'must_rerun': must_rerun,
        'zero_rows': zero_rows,
        'timeout_heavy': timeout_heavy,
        'rerun_command': rerun_command(district, kind, run_dir, must_rerun),
    }


def rerun_command(district: str, kind: str, run_dir: Path,
                  units: list[str]) -> str:
    if not units:
        return ''
    parts = [sys.executable, 'run_talukas_5q.py',
             '--district', district,
             '--out-dir', str(run_dir),
             '--workers', '4']
    if kind == 'talukas':
        parts.append('--talukas')
    if district == 'pune' and kind == 'strips':
        parts += ['--max-zoom', '19']
    parts += ['--only', ','.join(units), '--force']
    return ' '.join(shlex.quote(p) for p in parts)


def supplement_audit(folder: Path = ROOT) -> list[dict]:
    """Find *_city_rescrape.xlsx files whose places are missing from a master."""
    reports: list[dict] = []
    for path in sorted(folder.glob('*_city_rescrape.xlsx')):
        district = path.name[:-len('_city_rescrape.xlsx')]
        masters = [folder / f'{district}_mobile_clean.xlsx',
                   folder / f'{district}_mobile_all.xlsx']
        master = next((p for p in masters if p.exists()), None)
        supplement_rows = read_sheet(path, 'shops')
        filtered = [r for r in read_sheet(path, 'filtered_out')
                    if has_phone_signal(str(r.get('title') or ''))]
        supplement_rows += filtered
        supplement_ids = {place_id(r) for r in supplement_rows
                          if place_id(r)}
        master_ids: set[str] = set()
        if master is not None:
            for sheet in ('shops', 'review'):
                for row in read_sheet(master, sheet):
                    pid = place_id(row)
                    if pid:
                        master_ids.add(pid)
        missing = supplement_ids - master_ids
        reports.append({
            'file': path.name,
            'district': district,
            'master': str(master) if master else '',
            'supplement_places': len(supplement_ids),
            'missing_from_master': len(missing),
            'missing_titles': [
                str(r.get('title') or '') for r in supplement_rows
                if place_id(r) in missing
            ][:8],
        })
    return reports


def print_report(report: dict, timeout_warn: int) -> None:
    print('\n' + '=' * 78)
    print(f"{report['run_dir']}  ({report['kind']}, district="
          f"{report['district']})")
    print('=' * 78)
    counts = report['log_total']
    print('logs: ' + '  '.join(
        f'{k}={counts.get(k, 0)}' for k in LOG_PATTERNS) or 'logs: none')
    if counts.get('startup_disconnect'):
        print('note: startup connectivity probe dropped '
              f"{counts['startup_disconnect']}x but the runner retried; "
              'not counted as lost cells')
    print(f"units: {len(report['units'])}")
    flagged = [u for u, info in report['units'].items() if info['reasons']]
    for unit in flagged:
        info = report['units'][unit]
        print(f"  ! {unit:18s} final={info['final']} partial={info['partial']} "
              f"prev={info['prev']}  " + '; '.join(info['reasons']))
    if report['must_rerun']:
        print('\nMUST RERUN: ' + ', '.join(report['must_rerun']))
        print('CMD: ' + report['rerun_command'])
    else:
        print('\nNo crashed/missing/behind-final units found.')
    if report['timeout_heavy']:
        print('TIMEOUT-HEAVY (verify, not automatically failed): '
              + ', '.join(report['timeout_heavy']))
    only_zero = [u for u in report['zero_rows'] if u not in report['must_rerun']]
    if only_zero:
        print('ZERO-ROW finals (could be rural / verify): ' + ', '.join(only_zero))


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument('--run-dir', type=Path, action='extend', nargs='+',
                    default=[], help='run folder(s) to audit')
    ap.add_argument('--district', action='extend', nargs='+', default=[],
                    help='district slug(s); newest run folder is audited')
    ap.add_argument('--all', action='store_true',
                    help='audit every *_strips_* / *_talukas_* folder')
    ap.add_argument('--timeout-warn', type=int, default=10,
                    help='flag units with at least this many timeouts')
    ap.add_argument('--json', type=Path, default=None,
                    help='write the report as JSON')
    args = ap.parse_args()

    run_dirs: list[Path] = [p.resolve() for p in args.run_dir]
    for district in args.district:
        slug = district.strip().lower().replace(' ', '_')
        found = discover_run_dir(slug)
        if found is None:
            print(f'! no run folder for district {slug}')
            continue
        run_dirs.append(found)
    if args.all:
        run_dirs += sorted(
            p for p in ROOT.iterdir()
            if p.is_dir() and re.search(r'_(strips|talukas)_', p.name)
        )
    # Deduplicate while keeping order.
    seen = set()
    run_dirs = [p for p in run_dirs
                if not (str(p) in seen or seen.add(str(p)))]

    if not run_dirs:
        ap.error('give --run-dir, --district or --all')

    reports = [scan_run(path, args.timeout_warn) for path in run_dirs]
    for report in reports:
        print_report(report, args.timeout_warn)

    supplements = supplement_audit()
    if supplements:
        print('\n' + '=' * 78)
        print('CITY RESCRAPE SUPPLEMENTS')
        print('=' * 78)
        for item in supplements:
            if item['missing_from_master']:
                print(f"! {item['file']}: {item['missing_from_master']}/"
                      f"{item['supplement_places']} places missing from "
                      f"{Path(item['master']).name if item['master'] else '(no master)'}")
                for title in item['missing_titles'][:5]:
                    print('    - ' + title)
                print('  merge with: python merge_district_delivery.py '
                      f"--district {item['district']} "
                      f"--supplement {item['file']}")
            else:
                print(f"+ {item['file']}: all places present in "
                      f"{Path(item['master']).name if item['master'] else 'master'}")

    if args.json:
        payload = {'runs': reports, 'supplements': supplements}
        args.json.write_text(json.dumps(payload, indent=2, ensure_ascii=False),
                             encoding='utf-8')
        print(f'\nwrote {args.json}')
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
