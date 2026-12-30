"""Daily rebuild of the crew pull list workbook "FAT NM - Crew pull lists by priority (YYYY-MM-DD).xlsx".

Runs in the cloud (scheduled Claude task) from files read off SharePoint; it never edits an existing workbook.

Usage:
  python3 build/crew_daily.py --kit crew-build-kit.json.gz --onfile "On file status (auto).csv" --loose "Loose on file (auto).csv"
      --tracker "Site List - Linked Tracker - Additional Parcels.xlsx" --scan-time "12/15/2026 11:05 AM"
      --marks older.xlsx newer.xlsx ...   (earlier crew workbooks, OLDEST FIRST; a later file's mark wins)
      --date 2026-12-15 --out out/
      [--indexfile "Index on file (auto).csv"]   (2026-12-17: live index requests; without it the frozen 12/10 list in the kit is used)
Writes out/FAT NM - Crew pull lists by priority (<date>).xlsx and out/summary.json.

The kit (Hourly scan/Daily crew build kit/crew-build-kit.json.gz on SharePoint, not in this public repo) holds every
document from the 11/17 catalogue, the starter/next-round lists, the ground-team index workbooks and the First Title
printouts, already de-duplicated and sorted under First American's copy rules (built 12/15 from the 12/10 rebuild).
Each day only the On file status, the agents (tracker) and the crew's marks change.
"""
import argparse, collections, csv, datetime, gzip, json, os, re, sys
import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

ap = argparse.ArgumentParser()
ap.add_argument('--kit', required=True); ap.add_argument('--onfile', required=True); ap.add_argument('--loose', required=True)
ap.add_argument('--tracker', required=True); ap.add_argument('--marks', nargs='*', default=[])
ap.add_argument('--scan-time', required=True); ap.add_argument('--date', required=True); ap.add_argument('--out', default='out')
ap.add_argument('--prev-summary', default='')
ap.add_argument('--indexfile', default='', help='"Index on file (auto).csv" from the hourly scan; index requests are built from its has_index=no rows')
ap.add_argument('--catalog', default=os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', 'catalog', 'index.html'))
A = ap.parse_args()
DAY = datetime.date.fromisoformat(A.date)
NAME = f'FAT NM - Crew pull lists by priority ({A.date}).xlsx'


def n(x):
    x = str(x if x is not None else '').strip(); m = re.fullmatch(r'0*(\d+)', x); return m.group(1) if m else x.upper()


def bn(x):
    m = re.match(r'\d+', str(x)); return int(m.group()) if m else 10 ** 9


kit = json.load(gzip.open(A.kit, 'rt', encoding='utf-8'))
arch = {tuple(k): v for k, v in kit['arch']}
# ---------------- tracker: agent per APN
tr = {}; trst = {}
wbt = openpyxl.load_workbook(A.tracker, read_only=True, data_only=True)
for c in wbt['Tracker'].iter_rows(values_only=True):
    c = [('' if v is None else str(v)) for v in c]
    if len(c) > 9 and re.match(r'2M6ZNM', c[0]):
        tr[c[2].strip()] = c[1].strip()
        trst[c[2].strip()] = (c[10].strip().upper() if len(c) > 10 else '', c[13].strip() if len(c) > 13 else '')
if len(tr) < 250: sys.exit(f'tracker has only {len(tr)} parcel rows; refusing to build')
agent = lambda a: tr.get(a, '')
# 2026-12-30 (Jon): a parcel the agent has turned in (Ready for Review, Review Complete, or uploaded to the client) no longer
# drives the crew list; documents that serve only such parcels go to the 'Turned-in parcels only' tab instead.
TURNED_IN = ('READY FOR REVIEW', 'REVIEW COMPLETE')
turned_in = lambda a: a in trst and (trst[a][0] in TURNED_IN or bool(trst[a][1]))
NOT_NEEDED = re.compile(r"don.?t\s*need|not\s*need|no\s*need|not\s*needed", re.I)
# ---------------- on file
onf = list(csv.DictReader(open(A.onfile, encoding='utf-8-sig')))
if len(onf) < 5000: sys.exit(f'On file status has only {len(onf)} rows; refusing to build')
have = collections.defaultdict(set); anyw = collections.defaultdict(set); names = collections.defaultdict(list); ia = collections.defaultdict(list)
alldig = collections.defaultdict(str)
for r in onf:
    if r['kind'] == 'Documents':
        names[r['apn']].append(r['name']); alldig[r['county']] += ' ' + re.sub(r'\D', '', r['name'])
        if r['book'] and r['page']:
            k = (n(r['book']), n(r['page'])); have[r['apn']].add(k); anyw[(r['county'],) + k].add(r['apn'])
    else:
        ia[r['apn']].append(r['name'])
digits = {a: ' '.join(re.sub(r'\D', '', x) for x in v) for a, v in names.items()}
loose = {(x['apn'], n(x['book']), n(x['page'])) for x in csv.DictReader(open(A.loose, encoding='utf-8-sig'))}


def status(it):
    k = it['key']; c = k[0]; apns = [it['primary']] + it['others']
    if k[1] == 'INST':
        d = k[2]
        if len(d) >= 10:
            if any(d in digits.get(a, '') for a in apns): return 'on file'
            if d in alldig[c]: return 'elsewhere'
        return 'missing'
    b, p = k[1], k[2]
    if any((b, p) in have[a] or (a, b, p) in loose for a in apns): return 'on file'
    if anyw.get((c, b, p)): return 'elsewhere'
    if (c, b, p) in arch: return 'archive'
    return 'missing'


# ---------------- crew marks from every earlier workbook (oldest first; a later non-empty mark wins)
marks = {}; idxmarks = {}; OLD = {}
for fn in A.marks:
    wo = openpyxl.load_workbook(fn, read_only=True)
    for sh in wo.sheetnames:
        if ' - by priority' not in sh: continue
        cty = sh.split(' - ')[0]; hd = None; cnt = collections.Counter(); ci = 0
        for row in wo[sh].iter_rows(values_only=True):
            row = list(row) + [''] * 20
            if row[0] == 'Priority': hd = row; continue
            if not hd or not isinstance(row[1], int): continue
            if hd[2] == 'Doc type':
                cnt[row[0]] += 1
                if row[16] not in (None, '') or row[17] not in (None, ''):
                    marks[(cty, n(row[3]), n(row[4]))] = (row[16], row[17], row[0], row[10], row[2])
            else:
                ci += 1
                if row[10] not in (None, '') or row[11] not in (None, ''):
                    idxmarks[(cty, str(row[2]), str(row[4]))] = (row[10], row[11], row[0])
        OLD[cty] = (sum(cnt.values()), dict(cnt), ci)   # counts of the newest workbook given
# ---------------- place
out = {'Quay': [], 'Curry': []}; leftoff = []; agentref = []; elsewhere = []; stat = collections.Counter()
held = []; crewno = []   # 2026-12-30: docs for turned-in parcels only; docs the crew marked not needed
for it in kit['items']:
    st = status(it)
    stat[(it['county'], st)] += 1
    if st == 'on file': continue
    if it['act'] == 'drop': leftoff.append(it); continue
    if it['act'] == 'split': agentref.append(it); continue
    k = it['key']
    if st in ('elsewhere', 'archive'):
        where = (sorted(anyw.get(tuple(k), [])) if k[1] != 'INST' else ['(instrument number found in another parcel folder)']) if st == 'elsewhere' else ['Archive copy: ' + arch[tuple(k)]]
        elsewhere.append(dict(it, where=', '.join(where))); continue
    it = dict(it)
    fl = [it['flag']] if it['flag'] else []
    mk = marks.get((it['county'], n(it['book']), n(it['page']))) if not it['inst'] else None
    if mk and mk[1] and re.search(r'WRONG|doesn.t go|does not go|not exist', str(mk[1]), re.I):
        fl.append(f'Crew note from the last list: "{mk[1]}". Check the book and page against the index before pulling again.')
    it['flag'] = ' '.join(fl)
    g = it['group']
    it['prio'] = {'starter': 'P1', 'next': 'P2', 'other': 'P3'}[g] if it['county'] == 'Quay' else ('P1' if g in ('starter', 'next') else 'P2')
    it['mk'] = mk
    if mk and mk[1] and NOT_NEEDED.search(str(mk[1])): crewno.append(it); continue
    if all(turned_in(a) for a in [it['primary']] + it['others']): held.append(it); continue
    if turned_in(it['primary']):   # list it under a parcel the agents are still working
        op = next(a for a in it['others'] if not turned_in(a))
        it['others'] = [it['primary']] + [a for a in it['others'] if a != op]; it['primary'] = op
    out[it['county']].append(it)
left = collections.Counter(a for c in out for it in out[c] for a in [it['primary']] + list(it['others']))
idx = []; IDX_SRC = 'kit'
# The hourly scan also writes its index check into the read_as column of the Indexes & Abstracts rows of the On file status
# ('index' / 'not index'), so without --indexfile the same requests are built from onfile.csv.
irows = None
iamark = collections.defaultdict(list)
for r in onf:
    if r['kind'] == 'Indexes & Abstracts' and r.get('read_as') in ('index', 'not index'): iamark[r['apn']].append(r['read_as'])
if not A.indexfile and iamark:
    seen_c = {r['apn']: r['county'] for r in onf}
    cat0 = json.loads(re.search(r'<script id="data" type="application/json">(.*?)</script>', open(A.catalog, encoding='utf-8').read(), re.S).group(1).replace('<\\/', '</'))
    irows = [dict(county=p[0], apn=p[2], has_index='yes' if 'index' in iamark.get(p[2], []) else 'no', ia_files=' | '.join(ia.get(p[2], []))) for p in cat0['P']]
# 2026-12-17: index requests come from the scan's "Index on file (auto).csv" (an index is recognized by its name OR by being the
# same file as an index scan kept elsewhere, e.g. Abstracts - Cherie\Index), so pages the crew has pulled come off the next day.
# The kit's frozen 12/10 list is used only when that file is missing or looks incomplete.
if irows is not None or (A.indexfile and os.path.exists(A.indexfile)):
    if irows is None: irows = list(csv.DictReader(open(A.indexfile, encoding='utf-8-sig')))
    if len(irows) >= 250 and all(k in irows[0] for k in ('county', 'apn', 'has_index')):
        cat = json.loads(re.search(r'<script id="data" type="application/json">(.*?)</script>', open(A.catalog, encoding='utf-8').read(), re.S).group(1).replace('<\\/', '</'))
        P = {p[2]: p for p in cat['P']}
        kidx = {x['apn']: x for x in kit['idx']}
        for r in irows:
            c, a = r['county'], r['apn']
            if r['has_index'] != 'no' or c not in ('Quay', 'Curry') or a not in P: continue
            p = P[a]; k = kidx.get(a, {})
            have_ia = '; '.join(x.strip() for x in r.get('ia_files', '').split(' | ') if x.strip()) or 'nothing'
            if c == 'Curry':
                x = dict(county=c, prio='P3', what='Clerk tract index pages for the quarter(s) listed, patent to present', note='In the parcel folder now: ' + have_ia)
            else:
                ft = re.search(r'(?i)Section\s*\d.*No\.?\s*\d+', have_ia)
                x = dict(county=c, prio='P4', what='Tract (S-T-R) index, patent to 1986, hand copy',
                         note=('Only the First Title printout (1986 and later) is on file; no ground-team index or abstract for this quarter.' if ft and have_ia.count(';') == 0 else 'In the parcel folder now: ' + have_ia))
            x.update(str=k.get('str') or p[4], q=k.get('q') or p[5], apn=a, owner=p[3], fa=p[1])
            idx.append(x)
        IDX_SRC = 'live'
    else:
        print(f'WARNING: {A.indexfile} has {len(irows)} rows or wrong columns; using the 12/10 index list in the kit', file=sys.stderr)
elif A.indexfile:
    print(f'WARNING: {A.indexfile} not found; using the 12/10 index list in the kit', file=sys.stderr)
if IDX_SRC == 'kit':
    for x in kit['idx']:
        x = dict(x)
        if 'note_prefix' in x: x['note'] = x['note_prefix'] + ('; '.join(ia[x['apn']]) or 'nothing')
        idx.append(x)
# ---------------- write
wb = Workbook(); ws = wb.active; ws.title = 'Summary'
H = Font(bold=True, color='FFFFFF'); HF = PatternFill('solid', fgColor='1F4E78')
PF = {'P1': 'C6E0B4', 'P2': 'FFE699', 'P3': 'BDD7EE', 'P4': 'E2E2E2', 'P5': 'F8CBAD'}
YF = PatternFill('solid', fgColor='FFF2CC')
cols = ['Priority', '#', 'Doc type', 'Book', 'Page', 'Instrument #', 'Dated', 'Recorded', 'Grantor', 'Grantee', 'For parcel', 'Agent', 'Parcel docs left', 'Also needed for', 'Source', 'Note / flag', 'Pulled? (Y/N)', 'Crew notes']
widths = [8, 5, 9, 7, 7, 14, 11, 11, 28, 28, 15, 15, 9, 30, 22, 60, 9, 25]
icols = ['Priority', '#', 'S-T-R', 'Quarter call(s)', 'For parcel', 'Owner', 'FA file', 'Agent', 'What to pull', 'Note', 'Pulled? (Y/N)', 'Crew notes']
LAB = {('Quay', 'P1'): 'Starter parcels', ('Quay', 'P2'): 'Next-round parcels', ('Quay', 'P3'): 'All other Quay parcels', ('Quay', 'P4'): 'Index pages - Quay parcels with no pre-1986 index',
       ('Curry', 'P1'): 'Starter and next-round parcels', ('Curry', 'P2'): 'All other Curry parcels', ('Curry', 'P3'): 'Clerk index pages - Curry parcels with no tract index'}
wrap = Alignment(wrap_text=True, vertical='top')


def hdr(w, cs):
    w.append(cs)
    for c in w[w.max_row]: c.font = H; c.fill = HF; c.alignment = Alignment(wrap_text=True)


def sect(w, text, prio, ncol):
    w.append([text]); w.cell(row=w.max_row, column=1).font = Font(bold=True, size=12)
    for i in range(1, ncol + 1): w.cell(row=w.max_row, column=i).fill = PatternFill('solid', fgColor=PF[prio])


crew = {'Quay': 'Colin', 'Curry': 'Hanna'}; counts = {}; used_marks = set(); used_idx = set()
for county in ('Quay', 'Curry'):
    w = wb.create_sheet(f'{county} - by priority ({crew[county]})')
    for i, wd in enumerate(widths): w.column_dimensions[openpyxl.utils.get_column_letter(i + 1)].width = wd
    w.append([f'{county} County pull list by priority, for {crew[county]} (rebuilt {DAY:%a %m/%d/%Y}, from SharePoint as of {A.scan_time}). Covers every pending {county} parcel. Work top to bottom. Yellow notes say CHECK FIRST where the document may already be on SharePoint or may not be needed; one copy covers every parcel on the row. Name each copy by book and page (e.g. 0011-0566 WD.pdf) or by instrument number (e.g. 202112010004 WD.pdf).'])
    w.cell(row=1, column=1).font = Font(bold=True, size=13)
    prios = sorted({it['prio'] for it in out[county]} | {x['prio'] for x in idx if x['county'] == county})
    for prio in prios:
        docsg = [it for it in out[county] if it['prio'] == prio]; ix = [x for x in idx if x['county'] == county and x['prio'] == prio]
        w.append([])
        if docsg:
            np_ = len({it['primary'] for it in docsg})
            sect(w, f'{prio} - {LAB[(county, prio)]}  ({len(docsg)} documents, {np_} parcels)', prio, len(cols))
            counts[(county, prio)] = (LAB[(county, prio)], len(docsg), 'docs', np_)
            hdr(w, cols)
            docsg.sort(key=lambda it: (left[it['primary']], it['primary'], 0 if not it['inst'] else 1, bn(it['book']), bn(it['page']), it['inst']))
            for i, it in enumerate(docsg, 1):
                also = ', '.join(f"{a} ({agent(a)})" if agent(a) else a for a in it['others'])
                note = ' '.join(x for x in [it['flag']] + it['notes'] if x)
                key = (county, n(it['book']), n(it['page']))
                mk = marks.get(key) if not it['inst'] else None
                if mk: used_marks.add(key)
                w.append([prio, i, it['type'], it['book'], it['page'], it['inst'], it['dated'], it['rec'], it['gor'], it['gee'], it['primary'], agent(it['primary']), left[it['primary']], also, ', '.join(it['src']), note, mk[0] if mk else '', mk[1] if mk else ''])
                for c in w[w.max_row]: c.alignment = wrap
                if it['flag']: w.cell(row=w.max_row, column=16).fill = YF
        else:
            sect(w, f'{prio} - {LAB[(county, prio)]}  ({len(ix)} index requests)', prio, len(icols))
            counts[(county, prio)] = (LAB[(county, prio)], len(ix), 'index', len(ix))
            hdr(w, icols)
            for i, x in enumerate(sorted(ix, key=lambda x: (x['str'][4:], x['str'])), 1):
                mk = idxmarks.get((county, str(x['str']), str(x['apn'])))
                if mk: used_idx.add((county, str(x['str']), str(x['apn'])))
                w.append([prio, i, x['str'], x['q'], x['apn'], x['owner'], x['fa'], agent(x['apn']) or '(not assigned)', x['what'], x['note'], mk[0] if mk else '', mk[1] if mk else ''])
                for c in w[w.max_row]: c.alignment = wrap
    w.freeze_panes = 'A2'
# summary
ws.column_dimensions['A'].width = 12; ws.column_dimensions['B'].width = 55; ws.column_dimensions['C'].width = 22; ws.column_dimensions['D'].width = 70
ws.append([f'FAT NM - crew pull lists by priority (rebuilt {DAY:%a %m/%d/%Y}, all 287 pending parcels)']); ws['A1'].font = Font(bold=True, size=14)
ws.append([f'Status from the hourly upload scan as of {A.scan_time}. Agents from the Additional Parcels tracker. Quay goes to Colin, Curry to Hanna. First American copy rules applied. Pulled? and Crew notes entries from earlier lists were carried over to the same document. Rebuilt automatically each weekday morning as a new dated file; earlier files are not changed.'])
ws.append([]); hdr(ws, ['Priority', 'What', 'Count', 'How it is sorted'])
SORT = {'docs': 'Parcels with the fewest documents left first (quickest to finish), then book and page, then instrument numbers.', 'index': 'By township, range, section.'}
for county in ('Quay', 'Curry'):
    ws.append([f'{county} ({crew[county]})']); ws.cell(row=ws.max_row, column=1).font = Font(bold=True)
    for (c, p), (lab, cnt, kind, np_) in sorted(counts.items()):
        if c != county: continue
        ws.append([p, lab, f'{cnt} documents ({np_} parcels)' if kind == 'docs' else f'{cnt} index requests', SORT[kind]])
        for cc in ws[ws.max_row]: cc.alignment = wrap
prevname = os.path.basename(A.marks[-1]) if A.marks else ''
ws.append([]); ws.append([f'Previous list vs this one']); ws.cell(row=ws.max_row, column=1).font = Font(bold=True)
hdr(ws, ['County', 'Previous list (docs)', 'This list (docs)', 'Why it changed'])
for county in ('Quay', 'Curry'):
    o = OLD.get(county)
    otxt = f"{o[0]} ({', '.join(f'{k} {v}' for k, v in sorted(o[1].items()))}) + {o[2]} index requests" if o else ''
    ws.append([county, otxt, len(out[county]), 'Documents filed in the parcel folders since the previous list come off, and so do documents that now serve only turned-in parcels or that the crew marked not needed; anything else is unchanged.'])
    for cc in ws[ws.max_row]: cc.alignment = wrap
ws.append([])
lines = [
    "Sources, combined and de-duplicated by county + book + page (or instrument number): the 11/17 pull list and document catalogue; the starter and next-round workbooks; the ground-team index workbooks of 22 Quay parcels that had no list; and the 140 First Title Services plant printouts for Quay (1986 and later). New index pages or abstracts filed after 12/10 do not add document rows by themselves; ask for a source refresh when a new index comes in.",
    ("Index requests are rebuilt every day from what is in each parcel's Indexes & Abstracts folder (an index counts when its name says Index or it is the same file as an index scan in Abstracts - Cherie or the Quay County Indexes folder), so a pulled index comes off the next list." if IDX_SRC == 'live' else "Index requests are the 12/10 list (today's index check was not available)."),
    f"First American's rules (Mikaela, 10/21/2026): a released mortgage over 15 years old is not needed, nor its release or assignments; O&G leases met in the surface chain and their releases are needed; lease assignments and later mineral deeds outside the chain are not. {len(leftoff)} documents left off under these rules are on the 'Left off - FA rules' tab with the reason.",
    f"{len(agentref)} oil and gas leases, lease releases and mineral deeds signed by someone we do not see among the deed parties are on 'Agents only - O&G (crew skip)'. Crews do not pull these.",
    f"Only parcels still with the agents are on the crew lists. {len(held)} documents that serve only parcels already turned in (Ready for Review, Review Complete or uploaded to First American on the tracker) are on 'Turned-in parcels only' and are not pulled unless a reviewer asks for one. {len(crewno)} documents the crew marked as not needed (for example Dont Need) are on 'Crew said not needed'.",
    f"{len(elsewhere)} documents are already on SharePoint in another parcel's folder or in the TitleMind-Ken Archive; they are on 'In another parcel folder' for copying, not pulling. {len(kit['rs_rows'])} documents cited on agents' runsheets but on no list are on 'On runsheet, not on list' (from the 12/10 recheck; for agents to check).",
    "Releases we cannot sort between an oil and gas lease and an old mortgage stay on the list marked CHECK FIRST. Quay court and probate records are marked: check Basecamp first.",
    "R910377 is left out (its ground-team sheet is a copy of R910382's Section 17). Roosevelt (3 parcels) has no source yet and no crew; not on this list.",
    "These lists come from indexes, abstracts and plant printouts and are not examined, so some rows will be other tracts.",
]
for line in lines:
    ws.append([line]); ws.merge_cells(start_row=ws.max_row, start_column=1, end_row=ws.max_row, end_column=4); ws.cell(row=ws.max_row, column=1).alignment = wrap; ws.row_dimensions[ws.max_row].height = 62
lc = ['County', 'Priority', 'Doc type', 'Book', 'Page', 'Instrument #', 'Dated', 'Recorded', 'Grantor', 'Grantee', 'For parcel', 'Agent', 'Also needed for', 'Source']


def plain(it):
    g = it['group']
    pr = {'starter': 'P1', 'next': 'P2', 'other': 'P3'}[g] if it['county'] == 'Quay' else ('P1' if g != 'other' else 'P2')
    return [it['county'], pr, it['type'], it['book'], it['page'], it['inst'], it['dated'], it['rec'], it['gor'], it['gee'], it['primary'], agent(it['primary']), ', '.join(it['others']), ', '.join(it['src'])]


skey = lambda x: (x['county'] != 'Quay', x['primary'], bn(x['book']), bn(x['page']), x['inst'])
wa = wb.create_sheet('Agents only - O&G (crew skip)')
wa.append(["AGENTS ONLY - CREWS DO NOT PULL THESE. Oil and gas leases, lease releases and mineral deeds signed by someone we do not see in the parcel's surface chain. Outside the scope of work unless the signer owned the surface; if so, request that document through Basecamp."])
wa.cell(row=1, column=1).font = Font(bold=True, size=12, color='C00000')
hdr(wa, lc + ['Why it is here'])
for x in sorted(agentref, key=skey): wa.append(plain(x) + [x['reason']])
for title, rows, extra, eh in (('Left off - FA rules', leftoff, 'reason', 'Why left off'), ('In another parcel folder', elsewhere, 'where', 'Already in the folder of')):
    w2 = wb.create_sheet(title); hdr(w2, lc + (['Rule', eh] if extra == 'reason' else [eh]))
    for x in sorted(rows, key=skey):
        w2.append(plain(x) + ([x['rgroup'], x['reason']] if extra == 'reason' else [x['where']]))
    w2.freeze_panes = 'A2'
wr = wb.create_sheet('On runsheet, not on list')
wr.append(["AGENTS - FOR CHECKING, NOT PULLING. Documents cited on a parcel's current OR runsheet that are not on any pull list but are already on SharePoint at the path shown (found by the 12/10 recheck). They were not copied into the parcel folders. If the document belongs to the parcel, copy it into the parcel's Documents folder."])
wr.cell(row=1, column=1).font = Font(bold=True, size=12)
hdr(wr, ['County', 'For parcel', 'Agent', 'Book/page or inst', 'Runsheet doc type', 'File', 'Type check', 'Found at'])
for r in sorted(kit['rs_rows'], key=lambda r: (r[0], r[1])): wr.append([r[0], r[1], agent(r[1]), r[2], r[3], r[4], r[5], r[6]])
for i, wd in enumerate([8, 15, 15, 12, 24, 22, 14, 110]): wr.column_dimensions[openpyxl.utils.get_column_letter(i + 1)].width = wd
wr.freeze_panes = 'A3'
for title, rows, why in (('Turned-in parcels only', held, 'Every parcel this document serves is already turned in (Ready for Review, Review Complete or uploaded). Not pulled unless a reviewer asks for it.'),
                         ('Crew said not needed', crewno, 'The crew marked it not needed on an earlier list. Their mark is kept here; move it back only if an agent asks for it.')):
    w4 = wb.create_sheet(title)
    w4.append([f'{title.upper()} - NOT ON THE CREW LISTS. {why}'])
    w4.cell(row=1, column=1).font = Font(bold=True, size=12)
    hdr(w4, lc + ['Status of those parcels', 'Pulled? (Y/N)', 'Crew notes'])
    for x in sorted(rows, key=skey):
        sts = ', '.join(sorted({(trst.get(a, ('', ''))[0] or '?').title() for a in [x['primary']] + x['others']}))
        mk = x.get('mk')
        if mk: used_marks.add((x['county'], n(x['book']), n(x['page'])))
        w4.append(plain(x) + [sts, mk[0] if mk else '', mk[1] if mk else ''])
    w4.freeze_panes = 'A3'
w3 = wb.create_sheet('Crew marks - rows dropped')
hdr(w3, ['County', 'Was in', 'Book / S-T-R', 'Page / parcel', 'Doc type', 'Pulled? (Y/N)', 'Crew notes', 'Why it is off the list'])
for k, (pulled, notes, pr, apn, t) in sorted(marks.items(), key=lambda kv: tuple(map(str, kv[0]))):
    if k in used_marks: continue
    w3.append([k[0], pr, k[1], k[2], t, pulled, notes, 'Filed on SharePoint since that list, or no longer needed'])
for k, (pulled, notes, pr) in sorted(idxmarks.items()):
    if k in used_idx: continue
    w3.append([k[0], pr, k[1], k[2], 'index', pulled, notes, 'Index now on file'])
for s in [x for x in wb.worksheets[3:] if x.title != 'On runsheet, not on list']:
    for i, wd in enumerate([8, 7, 9, 7, 7, 14, 11, 11, 28, 28, 15, 15, 25, 22, 16, 70]): s.column_dimensions[openpyxl.utils.get_column_letter(i + 1)].width = wd
os.makedirs(A.out, exist_ok=True)
wb.save(os.path.join(A.out, NAME))
summ = dict(name=NAME, date=A.date, scan_time=A.scan_time,
            counts={f'{c} {p}': v[1] for (c, p), v in sorted(counts.items())},
            quay_docs=len(out['Quay']), curry_docs=len(out['Curry']), left_off=len(leftoff), agents_only=len(agentref),
            elsewhere=len(elsewhere), turned_in_only=len(held), crew_not_needed=len(crewno), marks_carried=len(used_marks) + len(used_idx), marks_total=len(marks) + len(idxmarks),
            previous=OLD, index_requests_from=IDX_SRC, index_requests=len(idx))
json.dump(summ, open(os.path.join(A.out, 'summary.json'), 'w'), indent=1)
print(json.dumps(summ))
