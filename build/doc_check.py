"""FAT NM document check: account for EVERY new file on the NM drive, and file the ones Claude reads with confidence.

Runs in the cloud (scheduled Claude task, a few times each weekday). Parcel data never goes in this public repo: every
input is downloaded from SharePoint at run time and every output is uploaded back to the Hourly scan folder.

  plan   python3 build/doc_check.py plan  --dir /tmp/dc [--limit 40]
         reads  New files (auto).csv, On file status (auto).csv, Claude reads (auto).csv (optional)
         writes to_read.csv  - pdf/tif/image files with no outcome yet, newest first, at most --limit
  match  python3 build/doc_check.py match --dir /tmp/dc
         reads  the same files + reads.jsonl (this run's readings, one JSON object per line), pull-index.csv,
                pull-index-firsttitle.csv, pull-parties.csv, parcels.csv, curry-sections.csv, quay-sections.csv, hold.csv (optional), tracker.xlsx (optional)
                writes Turned in (auto).csv when tracker.xlsx is given
         writes Claude reads (auto).csv  (all readings so far: earlier ones + this run's)
                copies.csv               (confident matches to copy: src path, apn, dest folder path, new name)
                Doc check ledger (auto).csv (one row per new file with its outcome; the outcomes add up to the total)
                summary.json
  log    python3 build/doc_check.py log --dir /tmp/dc   (after the copies: merges copy_results.csv into
                "Doc check copies (auto).csv" and re-writes the ledger so filed copies show as filed)

Outcomes (every new file gets exactly one):
  filed by name          the hourly scan copied it into the parcel(s) by its file name
  filed by reading       this check read it and copied it into the parcel(s); a document on a parcel's pull list whose
                         land (read from the document) is outside that parcel goes into the parcel's DNP folder (Jon 12/30)
  (a named upload an agent asked for in Basecamp is shown as 'needs a person' with the request, never copied by itself)
  already on file        the document (book-page or instrument) is already in every parcel folder that needs it, or the
                         same file (exact size) is already in a pending parcel's folder under any name or subfolder
  in a parcel folder     the crew put it straight into a pending parcel's Documents or Indexes & Abstracts folder
  index or abstract      a section index / abstract scan (Abstracts - Cherie etc.), handled by the scan's section copy
  not a title document   read and found not to be a recorded title document, or not a document file (workbook, image of
                         a form, etc.), or a project deliverable / management file
  duplicate              same document as another new file (same county + book-page / instrument, or same size + name)
  archive copy           in an archive folder (older work, not a new crew upload)
  late find (turned in)  a confident copy for a parcel already turned in on the tracker: not copied, for the reviewer
  needs a person         read, but no confident parcel; best guess given
  not read yet           waiting for a later run
"""
import argparse, csv, json, os, re, sys, collections

ap = argparse.ArgumentParser()
ap.add_argument('cmd', choices=['plan', 'match', 'log', 'union'])
ap.add_argument('--dir', required=True)
ap.add_argument('--limit', type=int, default=40)
A = ap.parse_args()
D = A.dir
J = lambda *p: os.path.join(D, *p)
DOCEXT = {'pdf', 'tif', 'tiff', 'jpg', 'jpeg', 'png'}
DNPDIR = {}


def rd(name, need=True):
    p = J(name)
    if not os.path.exists(p):
        if need: sys.exit(f'missing input: {name}')
        return []
    return list(csv.DictReader(open(p, encoding='utf-8-sig')))


def wr(name, rows, cols):
    with open(J(name), 'w', newline='', encoding='utf-8-sig') as f:
        w = csv.DictWriter(f, fieldnames=cols, extrasaction='ignore'); w.writeheader(); w.writerows(rows)


def n(x):
    x = str(x or '').strip(); m = re.fullmatch(r'0*(\d+)', x); return m.group(1) if m else x.upper()


def ref_key(county, ref):
    """name_ref / read ref -> ('bp', book, page) or ('inst', 12 digits)"""
    ref = str(ref or '').strip()
    m = re.fullmatch(r'(?:19|20)\d{10}', ref)
    if m: return (county, 'inst', ref)
    m = re.fullmatch(r'([0-9A-Za-z]+)\s*/\s*([0-9A-Za-z]+)', ref)
    if m: return (county, 'bp', n(m.group(1)), n(m.group(2)))
    return None


RCOLS = ['path', 'bytes', 'read_at', 'title_doc', 'doc_type', 'book', 'page', 'instrument', 'recorded', 'county', 'sections',
         'quarters', 'grantors', 'grantees', 'confidence', 'note']


def load_common():
    nf = rd('New files (auto).csv')
    if len(nf) < 100: sys.exit(f'New files (auto).csv has only {len(nf)} rows; refusing')
    onf = rd('On file status (auto).csv')
    if len(onf) < 5000: sys.exit(f'On file status has only {len(onf)} rows; refusing')
    reads = {(r['path'], str(r.get('bytes', ''))): r for r in rd('Claude reads (auto).csv', need=False)}
    return nf, onf, reads


DNP_RE = re.compile(r'\\Documents\\(DNP|Do Not Need)\\', re.I)   # agents' set-aside folders inside a parcel's Documents


def onfile_index(onf):
    """have counts the parcel's DNP / Do Not Need subfolders too, on purpose (Jon 12/30): a document an agent set aside
    there is never copied back into that parcel's main Documents folder."""
    global DNPDIR
    DNPDIR = {}   # apn -> its existing set-aside folder (path relative to the drive, as in parcels.csv)
    for r in onf:
        m = DNP_RE.search(r['path'])
        if m and r['apn'] not in DNPDIR: DNPDIR[r['apn']] = m.group(1)
    have = collections.defaultdict(set)   # apn -> {('bp',b,p) / ('inst',x)}
    where = collections.defaultdict(set)  # (county,'bp',b,p) -> apns holding it
    digits = collections.defaultdict(str)
    for r in onf:
        if r['kind'] != 'Documents': continue
        if r['book'] and r['page']:
            k = ('bp', n(r['book']), n(r['page'])); have[r['apn']].add(k); where[(r['county'],) + k].add(r['apn'])
        digits[r['apn']] += ' ' + re.sub(r'\D', '', r['name'])
    return have, where, digits


def load_need():
    pull = rd('pull-index.csv') + rd('pull-index-firsttitle.csv', need=False)
    need = collections.defaultdict(list)   # (county,'bp',b,p) / (county,'inst',x) -> [pull rows]
    for r in pull:
        if not r['book']: continue
        b, p = n(r['book']), n(r['page'])
        need[(r['county'], 'bp', b, p)].append(r)
        if re.fullmatch(r'(19|20)\d\d', b) and re.fullmatch(r'\d{8}', str(r['page']).strip()):
            need[(r['county'], 'inst', b + str(r['page']).strip())].append(r)
    return need


def named_on_file(r, need, have, where, digits):
    """a named upload outside the parcel folders: is that document already in the parcel folders?
    -> detail text, or '' when it must still be read"""
    if r['area'] not in ('incoming', 'county-records') or not r['name_ref']: return ''
    k = ref_key(r['county'], r['name_ref'])
    if not k: return ''
    apns = sorted({x['apn'] for x in need.get(k, [])})
    if apns:
        miss = [a for a in apns if not ((k[1:] in have[a]) if k[1] == 'bp' else (k[2] in digits.get(a, '')))]
        if not miss: return 'already in ' + ', '.join(apns)
        return ''
    if k[1] == 'bp' and where.get(k): return 'not on a pull list; already in ' + ', '.join(sorted(where[k]))
    return ''


def load_requests():
    """agents' Basecamp document requests: (county,'bp',b,p) / (county,'inst',x) -> {apn}. From the Basecamp doc check's
    request log and the 11/19-12/10 request extract (both optional)."""
    par = {p['apn']: p['county'] for p in rd('parcels.csv')}
    req = collections.defaultdict(set)
    for fn in ('Basecamp request log (auto).csv', 'Basecamp requests 11-19 to 12-10.csv'):
        for r in rd(fn, need=False):
            a = r.get('parcel', ''); c = par.get(a, r.get('county', ''))
            if not a or not c: continue
            cite = r.get('cite', '')
            m = re.search(r'((?:19|20)\d{10})', cite)
            if m: req[(c, 'inst', m.group(1))].add(a); continue
            m = re.search(r'(\d{1,4})\s*/\s*(\d{1,4})', cite)
            if m: req[(c, 'bp', n(m.group(1)), n(m.group(2)))].add(a)
    return req


def requested_copies(r, req, have, digits, parcels):
    """a named upload in Incoming whose book-page / instrument an agent asked for in Basecamp: copy to that parcel."""
    if r['area'] not in ('incoming', 'county-records') or not r['name_ref']: return None
    k = ref_key(r['county'], r['name_ref'])
    if not k or k not in req: return None
    cps = []; already = []
    for a in sorted(req[k]):
        if a not in parcels: continue
        onf = (k[1:] in have[a]) if k[1] == 'bp' else (k[2] in digits.get(a, ''))
        if onf: already.append(a); continue
        dt = re.sub(r'^[\d\s._-]+', '', os.path.splitext(os.path.basename(r['path']))[0]).strip() or 'DOC'
        cps.append(dict(src=r['path'], bytes=r['bytes'], apn=a, dest_folder=parcels[a]['folder'] + '\\Documents',
                        new_name=copy_name(k, dt, r['ext']), why='agent asked for ' + '/'.join(k[2:]) + ' in Basecamp'))
    return cps, already


def base_outcome(r, seen):
    """outcome decided without reading, or '' when the file must be read."""
    ext = r['ext'].lower(); area = r['area']
    if r['copied_to']: return 'filed by name', 'copied into ' + r['copied_to']
    dk = ref_key(r['county'], r['name_ref']) if r['name_ref'] else None
    sk = (r['bytes'], re.sub(r'\s*\(\d+\)$', '', os.path.splitext(os.path.basename(r['path']))[0]).lower())
    if re.match(r'(?i)^\s*Section\s*\d.*No\.?\s*\d+', os.path.basename(r['path'])) or '\\_Index Pages by Section' in r['path']:
        return 'index or abstract', 'index page / First Title printout'
    if area in ('parcel-documents', 'parcel-ia', 'parcel-other'):
        if area == 'parcel-ia': return 'in a parcel folder', 'Indexes & Abstracts of ' + r['apn']
        if area == 'parcel-other': return 'in a parcel folder', 'agent file in the parcel folder of ' + r['apn']
        if ext not in DOCEXT: return 'not a title document', 'file type .' + ext + ' in parcel ' + r['apn']
        if r['name_ref']: return 'in a parcel folder', f"{r['apn']} (named {r['name_ref']})"
        return '', ''   # unnamed crew file in a parcel folder: read it so it counts on the pull lists
    if r.get('same_file_in'): return 'already on file', 'same file already in ' + r['same_file_in']
    if area == 'cherie': return 'index or abstract', 'Abstracts - Cherie (section copy by the scan)'
    if area in ('project-folder', 'management'): return 'not a title document', area + ' file'
    if re.search(r'(?i)\\(Mays archived|Archive)\\', r['path']): return 'archive copy', 'older work kept in an archive folder'
    if ext not in DOCEXT: return 'not a title document', 'file type .' + ext
    for k in (dk, ('sz',) + sk):
        if k and k in seen: return 'duplicate', 'same document as ' + seen[k]
    if dk: seen[dk] = r['path']
    seen[('sz',) + sk] = r['path']
    return '', ''


def plan():
    nf, onf, reads = load_common()
    have, where, digits = onfile_index(onf)
    req = load_requests(); parcels = {p['apn']: p for p in rd('parcels.csv')}; need = load_need()
    seen = {}; todo = []
    for r in nf:
        o, _ = base_outcome(r, seen)
        if o: continue
        if requested_copies(r, req, have, digits, parcels): continue
        if named_on_file(r, need, have, where, digits): continue
        if (r['path'], str(r['bytes'])) in reads: continue
        todo.append(r)
    pri = {'incoming': 0, 'parcel-documents': 0, 'county-records': 1}
    todo.sort(key=lambda r: r['created'], reverse=True)
    todo.sort(key=lambda r: pri.get(r['area'], 2))
    wr('to_read.csv', todo[:A.limit], list(nf[0].keys()))
    print(json.dumps(dict(new_files=len(nf), to_read_total=len(todo), this_run=min(len(todo), A.limit))))


FAM = [{'WD', 'SWD', 'QCD', 'QC', 'DEED', 'WARRANTY DEED', 'QUITCLAIM DEED', 'CD', 'PD', 'PR DEED', 'MD', 'MINERAL DEED', 'PAT', 'PATENT', 'TD', 'GD', 'DIST DEED'},
       {'MTG', 'MORTGAGE', 'DOT', 'REL', 'RELEASE', 'REL MTG', 'ASGN', 'ASSIGNMENT', 'SAT', 'SATISFACTION'},
       {'OGL', 'O&G LEASE', 'OIL AND GAS LEASE', 'LEASE', 'REL OGL', 'OGL REL'},
       {'AFF', 'AFFIDAVIT', 'AOH', 'MISC', 'AGMT', 'AGREEMENT', 'POA', 'ESMT', 'EASEMENT', 'ROW', 'DC', 'DEATH CERT'}]


def fam(t):
    t = re.sub(r'[^A-Z& ]', ' ', str(t or '').upper()).strip(); t = re.sub(r'\s+', ' ', t)
    for i, f in enumerate(FAM):
        if t in f or t.split(' ')[0] in f: return i
    return -1


def norm_sec(s):
    m = re.match(r'\s*S?(\d{1,2})\D+T?(\d{1,2})N\D+R?(\d{2})E?', str(s), re.I)
    return f'S{int(m.group(1)):02d}-T{int(m.group(2))}N-R{int(m.group(3))}E' if m else ''


def surnames(s):
    return {w for w in re.findall(r'[A-Z]{3,}', str(s or '').upper()) if w not in {'THE', 'AND', 'ETUX', 'ETAL', 'ETVIR', 'INC', 'LLC', 'TRUST', 'TRUSTEE', 'UNITED', 'STATES', 'AMERICA', 'BANK', 'COMPANY', 'CORP', 'LAND', 'CATTLE', 'RANCH', 'ESTATE', 'MRS', 'HIS', 'WIFE', 'HUSBAND', 'LIVING', 'REVOCABLE', 'FAMILY', 'NEW', 'MEXICO'}}


def match():
    nf, onf, reads = load_common()
    have, where, digits = onfile_index(onf)
    parcels = {p['apn']: p for p in rd('parcels.csv')}
    need = load_need()
    parties = collections.defaultdict(set)
    chain = collections.defaultdict(set)   # apn -> surnames anywhere in its pull list (its chain of title)
    for r in rd('pull-parties.csv'):
        s = surnames(r['grantor']) | surnames(r['grantee'])
        chain[r['apn']] |= s
        parties[(r['county'], 'bp', n(r['book']), n(r['page']))] |= s
        if r.get('inst'): parties[(r['county'], 'inst', re.sub(r'\D', '', r['inst']))] |= s
    secs = collections.defaultdict(set)   # apn -> sections
    bysec = collections.defaultdict(set)
    for fn in ('curry-sections.csv', 'quay-sections.csv'):
        for r in rd(fn, need=False):
            for s in re.split(r'[,;]', r['sections']):
                s = norm_sec(s)
                if s: secs[r['apn']].add(s); bysec[s].add(r['apn'])
    # this run's readings
    new = []
    if os.path.exists(J('reads.jsonl')):
        for line in open(J('reads.jsonl'), encoding='utf-8'):
            line = line.strip()
            if not line: continue
            x = json.loads(line); x = {k: ('; '.join(v) if isinstance(v, list) else v) for k, v in x.items()}
            reads[(x['path'], str(x.get('bytes', '')))] = {k: x.get(k, '') for k in RCOLS}
            new.append(x['path'])
    wr('Claude reads (auto).csv', sorted(reads.values(), key=lambda r: r['read_at']), RCOLS)
    copies = []; seen = {}; ledger = []; req = load_requests()
    done = {(r['src'], r['apn']) for r in rd('Doc check copies (auto).csv', need=False) if r.get('result', '').startswith(('copied', 'exists', 'removed'))}
    for r in nf:
        o, d = base_outcome(r, seen)
        row = dict(created=r['created'], county=r['county'], area=r['area'], apn=r['apn'], ext=r['ext'], path=r['path'],
                   outcome=o, detail=d, read_as='', best_guess='')
        rq = None if o else requested_copies(r, req, have, digits, parcels)
        if rq:
            # 12/17: not copied automatically. The Garland leases an agent asked for were filed by the crew and later taken
            # out of the parcel folder again (agent's choice), so a request match goes to a person instead.
            cps, already = rq
            if cps:
                row.update(outcome='needs a person', detail='agent asked for it in Basecamp for ' + ', '.join(c['apn'] for c in cps) + '; not in that parcel folder now (check it was not removed on purpose)')
            else:
                row.update(outcome='already on file', detail='asked for in Basecamp; already in ' + ', '.join(already))
        elif not o and named_on_file(r, need, have, where, digits):
            row.update(outcome='already on file', detail=named_on_file(r, need, have, where, digits))
        elif not o:
            rr = reads.get((r['path'], str(r['bytes'])))
            if not rr:
                row['outcome'] = 'not read yet'
            else:
                o, d, guess, cps = judge(r, rr, need, have, digits, parties, secs, bysec, parcels, chain)
                row.update(outcome=o, detail=d, best_guess=guess,
                           read_as=' '.join(x for x in [rr['doc_type'], f"{rr['book']}/{rr['page']}" if rr['book'] else '', rr['instrument'], rr['sections']] if x))
                for c in cps:
                    if (r['path'], c['apn']) in done: continue
                    copies.append(c)
                prev = sorted(a for (sp, a) in done if sp == r['path'])
                if prev and row['outcome'] in ('already on file', 'filed by reading'):
                    row.update(outcome='filed by reading', detail='copied into ' + ', '.join(prev))
        ledger.append(row)
    # 2026-12-30 (Jon): nothing is copied into a parcel once it is turned in on the tracker (Ready for Review, Review Complete
    # or uploaded to the client). Those finds stay in the ledger as 'late find (turned in)' for the reviewer. The same list is
    # written to "Turned in (auto).csv" for the hourly scan on JONDESK, which applies the same rule.
    ti = turned_in()
    if ti:
        lc = [c for c in copies if c['apn'] in ti]
        copies = [c for c in copies if c['apn'] not in ti]
        for row in ledger:
            mine = sorted({c['apn'] + (' (DNP)' if c.get('dnp') else '') for c in lc if c['src'] == row['path']})
            if mine and not any(c['src'] == row['path'] for c in copies):
                row.update(outcome='late find (turned in)', detail='would copy into ' + ', '.join(mine) + '; parcel already turned in, for the reviewer')
    # hold.csv 'pull' rows (parcels whose pull list came from a wrong index sheet): never copy into them; a person decides
    held = {h['apn'].strip() for h in rd('hold.csv', need=False) if h.get('kind') == 'pull' and h.get('apn')}
    if held:
        hc = [c for c in copies if c['apn'] in held]
        copies = [c for c in copies if c['apn'] not in held]
        for row in ledger:
            if any(c['src'] == row['path'] for c in hc) and not any(c['src'] == row['path'] for c in copies):
                row.update(outcome='needs a person', detail='planned copy into a held parcel (hold.csv): ' + ', '.join(sorted({c['apn'] for c in hc if c['src'] == row['path']})))
    for c in copies: c['src_area'] = 'parcel' if c['src'].count('\\File Numbers\\') else 'other'
    wr('copies.csv', copies, ['src', 'bytes', 'apn', 'dest_folder', 'new_name', 'why', 'src_area', 'dnp'])
    write_ledger(ledger)
    print(json.dumps(dict(read_this_run=len(new), copies_planned=len(copies), outcomes=collections.Counter(r['outcome'] for r in ledger), total=len(ledger))))


TURNED_IN = ('READY FOR REVIEW', 'REVIEW COMPLETE')


def turned_in():
    """apns turned in on the tracker (tracker.xlsx in --dir, optional). Writes "Turned in (auto).csv" (apn,status)."""
    p = J('tracker.xlsx')
    if not os.path.exists(p): return set()
    import openpyxl
    st = {}
    for c in openpyxl.load_workbook(p, read_only=True, data_only=True)['Tracker'].iter_rows(values_only=True):
        c = [('' if v is None else str(v)).strip() for v in c]
        if len(c) > 13 and re.match(r'2M6ZNM', c[0]) and c[2]:
            if c[10].upper() in TURNED_IN or c[13]: st[c[2]] = c[10].upper() or 'UPLOADED'
            else: st.setdefault(c[2], '')
    if len(st) < 250: sys.exit(f'tracker has only {len(st)} parcel rows; refusing')
    ti = {a for a, v in st.items() if v}
    wr('Turned in (auto).csv', [dict(apn=a, status=st[a]) for a in sorted(ti)], ['apn', 'status'])
    return ti


def judge(r, rr, need, have, digits, parties, secs, bysec, parcels, chain):
    """-> outcome, detail, best guess, [copies]"""
    county = r['county'] or rr.get('county', '')
    if str(rr['title_doc']).lower() in ('no', 'false', '0'):
        return 'not a title document', 'read: ' + (rr['doc_type'] or rr['note'] or 'not a recorded document'), '', []
    if re.search(r'INDEX|ABSTRACT|CHAIN OF TITLE', str(rr['doc_type'] or '').upper()):
        sx = rr['sections'] or ''
        return 'index or abstract', 'read as ' + str(rr['doc_type']) + ((' for ' + sx) if sx else ''), '', []
    keys = []
    if rr['book'] and rr['page']: keys.append((county, 'bp', n(rr['book']), n(rr['page'])))
    inst = re.sub(r'\D', '', str(rr['instrument'] or ''))
    if len(inst) == 12: keys.append((county, 'inst', inst))
    rsecs = {norm_sec(s) for s in re.split(r'[;,]', rr['sections'] or '') if norm_sec(s)}
    rnames = surnames(rr['grantors']) | surnames(rr['grantees'])
    guess_apns = sorted({a for s in rsecs for a in bysec.get(s, ())})
    guess = ('land in ' + ', '.join(sorted(rsecs)) + (': parcels ' + ', '.join(guess_apns) if guess_apns else ': no pending parcel in that section')) if rsecs else ''
    if r['area'] == 'parcel-documents':
        # the crew already filed it; the reading only names it (book-page) for the record
        return 'in a parcel folder', f"{r['apn']} (read as {' '.join(k[2] + '/' + k[3] if k[1] == 'bp' else k[2] for k in keys) or 'no recording number'})", guess, []
    hits = [(k, row) for k in keys for row in need.get(k, [])]
    if not hits:
        # not on any pull list (agent requests, chain documents the lists missed): file it when the land read from the
        # document is a pending parcel's section AND a party on it is in that parcel's chain of title
        if keys and rsecs and str(rr['confidence']).lower() == 'high':
            # FA copy rule (10/21): released mortgages over 15 years old are not needed; a pre-1976 mortgage is taken as released
            yr = re.search(r'(1[89]\d\d|20\d\d)', str(rr.get('recorded') or ''))
            yr = int(yr.group(1)) if yr else None
            if yr is None and len(inst) == 12 and inst[:2] in ('19', '20'): yr = int(inst[:4])   # Quay instrument numbers start with the year
            if yr is None and county == 'Curry' and str(rr['book']).isdigit() and int(rr['book']) < 150: yr = 1970   # Curry books under 150 are before about 1975
            dt = str(rr['doc_type'] or '').upper()
            if yr and ((re.search(r'REL|SAT', dt) and re.search(r'MTG|MORT|LIEN', dt) or re.fullmatch(r'(PARTIAL )?REL(EASE)?|SAT', dt.strip())) and yr < 2011
                       or re.search(r'^(MTG|MORTGAGE|AM|ASSIGNMENT OF MORTGAGE|AMORTIZATION MORTGAGE|REAMORTIZATION AGREEMENT)$', dt.strip()) and yr < 1976):
                return 'not needed', f'old mortgage/release ({yr}), not needed under the FA copy rule', guess, []
            k = keys[0]; cps = []; already = []
            for a in guess_apns:
                if not (rnames & chain.get(a, set())): continue
                if ('\\' + a + '\\') in r['path']: already.append(a); continue   # the file already sits in this parcel's folder
                onf = (k[1:] in have[a]) if k[1] == 'bp' else (k[2] in digits.get(a, ''))
                if onf: already.append(a); continue
                cps.append(dict(src=r['path'], bytes=r['bytes'], apn=a, dest_folder=parcels[a]['folder'] + '\\Documents',
                                new_name=copy_name(k, rr['doc_type'], r['ext']), why='land + chain names (not on pull list) ' + '/'.join(k[2:])))
            if cps:
                return 'filed by reading', 'copy into ' + ', '.join(c['apn'] for c in cps) + ' (not on pull list)' + (('; already in ' + ', '.join(already)) if already else ''), guess, cps
            if already: return 'already on file', 'already in ' + ', '.join(already), guess, []
        why = 'recording number not on any pull list' if keys else 'no recording number read'
        return 'needs a person', why, guess, []
    if str(rr['confidence']).lower() not in ('high',):
        return 'needs a person', 'reading not sure of the recording number', guess or 'pull list: ' + ', '.join(sorted({h[1]['apn'] for h in hits})), []
    cps = []; already = []; weak = []
    for k, row in hits:
        a = row['apn']
        if a in [c['apn'] for c in cps] or a in already: continue
        onf = (k[1:] in have[a]) if k[1] == 'bp' else (k[2] in digits.get(a, ''))
        if onf: already.append(a); continue
        tf = fam(rr['doc_type']); lf = fam(row['doctype'])
        type_ok = tf < 0 or lf < 0 or tf == lf
        name_ok = bool(rnames & parties.get(k, set()))
        land_ok = bool(rsecs & secs.get(a, set()))
        land_out = bool(rsecs) and bool(secs.get(a)) and not land_ok
        if type_ok and land_out:
            # 2026-12-30 (Jon): on this parcel's pull list (it came up in the chain) but the land read from the document is
            # outside the parcel: copy it, straight into the parcel's DNP folder, never its main Documents folder
            nm = copy_name(k, row['doctype'] or rr['doc_type'], r['ext'])
            cps.append(dict(src=r['path'], bytes=r['bytes'], apn=a, dest_folder=parcels[a]['folder'] + '\\Documents\\' + DNPDIR.get(a, 'DNP'),
                            new_name=nm, dnp='yes',
                            why=f"on pull list {row['doctype']} {'/'.join(k[2:])} but land read ({', '.join(sorted(rsecs))}) is outside the parcel: DNP"))
        elif type_ok and (name_ok or land_ok):
            nm = copy_name(k, row['doctype'] or rr['doc_type'], r['ext'])
            cps.append(dict(src=r['path'], bytes=r['bytes'], apn=a, dest_folder=parcels[a]['folder'] + '\\Documents', new_name=nm,
                            why=('names ' if name_ok else '') + ('land ' if land_ok else '') + f"match pull list {row['doctype']} {'/'.join(k[2:])}"))
        else:
            weak.append(f"{a} ({'type differs' if not type_ok else 'no name or land match'})")
    if cps:
        return 'filed by reading', 'copy into ' + ', '.join(c['apn'] + (' (DNP)' if c.get('dnp') else '') for c in cps) + (('; already on file in ' + ', '.join(already)) if already else ''), guess, cps
    if already:
        return 'already on file', 'already in ' + ', '.join(already) + (('; not for ' + '; '.join(weak)) if weak else ''), guess, []
    return 'needs a person', 'pull list number matches but ' + '; '.join(weak), guess, []


def copy_name(k, dtype, ext):
    label = re.sub(r'[^A-Za-z0-9&]+', ' ', str(dtype or 'DOC')).strip().upper()[:12] or 'DOC'
    if k[1] == 'bp':
        b, p = k[2], k[3]
        num = f'{int(b):04d}-{int(p):04d}' if b.isdigit() and p.isdigit() else f'{b}-{p}'
    else:
        num = k[2]
    return f'{num} {label} (read).{ext.lower() or "pdf"}'


LCOLS = ['created', 'county', 'area', 'apn', 'ext', 'outcome', 'detail', 'read_as', 'best_guess', 'path']


def write_ledger(ledger):
    ledger.sort(key=lambda r: (r['created'], r['path']), reverse=True)
    wr('Doc check ledger (auto).csv', ledger, LCOLS)
    cnt = collections.Counter(r['outcome'] for r in ledger)
    json.dump(dict(total=len(ledger), outcomes=cnt, adds_up=sum(cnt.values()) == len(ledger)), open(J('summary.json'), 'w'), indent=1)


def log():
    """merge copy_results.csv (src,apn,new_name,result,item_id,at) into the running copies log; mark the ledger rows."""
    old = rd('Doc check copies (auto).csv', need=False)
    res = rd('copy_results.csv', need=False)
    allr = old + res
    wr('Doc check copies (auto).csv', allr, ['at', 'src', 'apn', 'new_name', 'result', 'item_id'])
    led = rd('Doc check ledger (auto).csv')
    ok = collections.defaultdict(list); bad = collections.defaultdict(list); there = collections.defaultdict(list)
    for r in res:
        rs = r['result'].strip().lower()
        if rs.startswith('copied'): ok[r['src']].append(r['apn'])
        elif rs.startswith('exist') or 'already exists' in rs or 'namealreadyexists' in rs:
            there[r['src']].append(r['apn'])  # the copy was already in that folder: on file, not a failure
        else: bad[r['src']].append(r['apn'] + ' (' + r['result'] + ')')
    for r in led:
        p = r['path']
        if r['outcome'] == 'filed by reading' and p in bad and p not in ok:
            r['outcome'] = 'needs a person'; r['detail'] = 'copy failed: ' + ', '.join(bad[p]) + ((('; already in ' + ', '.join(there[p])) if there[p] else ''))
        elif p in ok:
            r['detail'] = 'copied into ' + ', '.join(ok[p]) + ((('; already in ' + ', '.join(there[p])) if there[p] else ''))
        elif p in there and r['outcome'] in ('filed by reading', 'needs a person'):
            r['outcome'] = 'already on file'; r['detail'] = 'already in ' + ', '.join(there[p])
    write_ledger(led)
    print(open(J('summary.json')).read())


def union():
    """before upload: fold in rows another run (or a person) saved since this run downloaded them, so overlapping runs
    never drop each other's work. Reads the fresh copies from <dir>/latest/ and rewrites the two outputs in <dir>."""
    for name, key in (('Claude reads (auto).csv', lambda r: (r['path'], str(r.get('bytes', '')))),
                      ('Doc check copies (auto).csv', lambda r: (r['src'], r['apn'], r['new_name'], r['result'][:6]))):
        mine = rd(name, need=False); fresh = rd(os.path.join('latest', name), need=False)
        if not fresh: print(name, 'no fresh copy; kept', len(mine)); continue
        have = {key(r) for r in mine}; add = [r for r in fresh if key(r) not in have]
        cols = list((mine or fresh)[0].keys())
        rows = mine + add
        if name.startswith('Claude'): rows.sort(key=lambda r: r.get('read_at', ''))
        else: rows.sort(key=lambda r: r.get('at', ''))
        wr(name, rows, cols)
        print(name, 'mine', len(mine), 'added from fresh', len(add), 'total', len(rows))


{'plan': plan, 'match': match, 'log': log, 'union': union}[A.cmd]()
