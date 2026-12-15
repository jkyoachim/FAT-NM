"""Build crew-list/index.html (all 287 pending parcels) from the crew pull list workbook
the crew pull list workbook (from 12/15 a new dated file each weekday, built by build/crew_daily.py).

Usage: python3 build/build_crew_list.py "<workbook.xlsx>" <repo dir>
The hourly scan keeps the On file column current through build/refresh_onfile.py (crew-list section).
"""
import json, re, sys, openpyxl

wbfn, repo = sys.argv[1], sys.argv[2]
wb = openpyxl.load_workbook(wbfn, read_only=True, data_only=True)
s = lambda v: '' if v is None else str(v).strip()
R = []   # [county, prio, type, book, page, inst, dated, rec, grantor, grantee, apn, agent, also, source, note, kind, where, onfile]
for sh in wb.sheetnames:
    if ' - by priority' not in sh:
        continue
    county = sh.split(' - ')[0]; hd = None
    for row in wb[sh].iter_rows(values_only=True):
        row = list(row) + [None] * 20
        if row[0] == 'Priority':
            hd = row; continue
        if not hd or not isinstance(row[1], int):
            continue
        if hd[2] == 'Doc type':
            R.append([county, s(row[0]), s(row[2]), s(row[3]), s(row[4]), s(row[5]), s(row[6]), s(row[7]), s(row[8]), s(row[9]),
                      s(row[10]), s(row[11]), s(row[13]), s(row[14]), s(row[15]), 'p', '', ''])
        else:   # index request: S-T-R in book, quarters in page
            R.append([county, s(row[0]), 'INDEX', s(row[2]), s(row[3]), '', '', '', s(row[5]), '', s(row[4]), s(row[7]), '', s(row[8]),
                      s(row[9]), 'i', '', ''])
ws = wb['In another parcel folder']
for row in list(ws.iter_rows(values_only=True))[1:]:
    if not row[0]: continue
    R.append([s(row[0]), s(row[1]), s(row[2]), s(row[3]), s(row[4]), s(row[5]), s(row[6]), s(row[7]), s(row[8]), s(row[9]),
              s(row[10]), s(row[11]), s(row[12]), s(row[13]), '', 'c', s(row[14]), ''])
ws = wb['On runsheet, not on list']
for row in list(ws.iter_rows(values_only=True))[2:]:
    if not row[0]: continue
    bp = s(row[3]); b, _, p = bp.partition('/')
    R.append([s(row[0]), '', s(row[4]), b if p else '', p, '' if p else bp, '', '', '', '', s(row[1]), s(row[2]), '', 'Agent runsheet',
              f'File: {s(row[5])} ({s(row[6])})', 'r', s(row[7]), ''])
title = s(wb['Summary']['A1'].value)
m = re.search(r'rebuilt \w+ (\d\d/\d\d/\d{4})', title)
built = m.group(1) if m else ''
sub = s(wb['Summary']['A2'].value)
m = re.search(r'as of (.+?)\. ', sub)
asof = m.group(1) if m else ''
tpl = open(f'{repo}/build/crew_list_shell.html', encoding='utf-8').read()
import os
blob = json.dumps({'R': R, 'built': built, 'asof': asof, 'wb': os.path.basename(wbfn)}, ensure_ascii=False, separators=(',', ':')).replace('</', '<\\/')
open(f'{repo}/crew-list/index.html', 'w', encoding='utf-8').write(tpl.replace('__DATA__', blob))
print(len(R), 'rows', {k: sum(1 for r in R if r[15] == k) for k in 'picr'})
