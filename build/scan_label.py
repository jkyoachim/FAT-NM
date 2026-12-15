"""Print the last real hourly-scan run from "Scan runs (auto).csv" as two tab-separated fields:
run id (as in build/last_log_run.txt, e.g. 2026-12-15 11:05) and the site label (e.g. 12/15 11:05 AM CT).
Usage: python3 build/scan_label.py "<Scan runs (auto).csv>" """
import csv, datetime, sys
rows = [r for r in csv.DictReader(open(sys.argv[1], encoding='utf-8-sig')) if r.get('dryrun') == 'False']
run = rows[-1]['run']
t = datetime.datetime.strptime(run, '%Y-%m-%d %H:%M')
print(f"{run}\t{t.month}/{t.day} {t.strftime('%I:%M %p').lstrip('0')} CT")
