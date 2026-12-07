"""Build the FAT NM daily per-agent summary emails (one per remote agent).

Usage:
  python3 build/agent_daily.py --tracker <read_resource dump of the Additional Parcels tracker, sheets AGENTS + Tracker>
                               [--ref origin/main] [--since "2026-11-30 07:30"] [--extra "Jim Knotwell=jim@example.com"]
                               [--out /tmp/agent-daily]

Reads (nothing is written anywhere except --out):
  - catalog/index.html at --ref (hourly scan pushes it): what is filed in each parcel folder now;
  - the same file at the last commit before --since: what was filed then (the difference = new since last summary);
  - build/pull-index-slim.csv: each parcel's pull list (county, apn, book, page, doc type) from the 11/17 catalogue;
  - the tracker dump: Agent per parcel (Tracker tab) and agent email (AGENTS tab), read live each morning.
Writes --out/emails.json ([{agent,to,cc,subject,html,text}]) and --out/report.txt.
No agent names or emails are stored in this repository.
"""
import argparse, collections, csv, datetime, html, json, os, re, subprocess, sys
from zoneinfo import ZoneInfo

CT = ZoneInfo('America/Chicago')
CC = ['charlie@vresolutions.com', 'Stephanie@vresolutions.com']
RX = re.compile(r'<script id="data" type="application/json">(.*?)</script>', re.S)

# Pull-list rows that do not count toward "complete" (FA copy rules 10/21/2026: released mortgages over 15 years old
# and their releases, and assignments, are not needed; releases we cannot sort are conditional). Patents are covered
# by the GLO patent PDFs already filed in every parcel's Documents folder.
MTG = {'MTG', 'AMTG', 'AMT', 'AMORT. MTG', 'A MTG', 'AMGT', 'SUB', 'MOD', 'FIN', 'UCC', 'DT', 'DOT', 'MORTGAGE', 'MIG', 'MME'}
REL = {'REL', 'RELEASE', 'RR', 'RLI', 'SAT', 'SATISFACTION', 'PRL', 'REL MISC'}
ASG = {'ASG', 'ASSIGN', 'ASSIGNMENT', 'ASSN', 'ASN', 'AGN', 'ALS', 'A/OGL', 'ASG OGL'}
PAT = {'PAT', 'PATENT'}

# Known problem parcels, kept accurate by hand (Jon / Charlie / Stephanie decisions).
PARCEL_NOTES = {
    'R910377': 'On hold for the real Section 18, T6N-R31E index. The index sheet first filed in this folder was a copy of the Section 17 sheet (R910382), so documents filed from it may belong to Section 17. The Quay crew has been asked for the Section 18 index.',
}
HELD = {'R007299'}   # unassigned; Jon decides


def git(*a):
    return subprocess.run(['git', *a], capture_output=True, text=True, check=True).stdout


def catalog_at(ref):
    t = git('show', f'{ref}:catalog/index.html')
    return json.loads(RX.search(t).group(1).replace('<\\/', '</'))


def commit_before(ref, when):
    out = git('log', ref, f'--before={when.isoformat()}', '-1', '--format=%H %cI', '--', 'catalog/index.html').strip()
    return out.split() if out else (None, None)


def bp(name):
    m = re.match(r'\s*(\d{1,4})\s*[-_]{1,2}\s*(\d{1,4})', name)
    return (int(m.group(1)), int(m.group(2))) if m else None


def num(x):
    try:
        return int(str(x).strip())
    except ValueError:
        return None


def counts_toward(row):
    t = row['doctype'].upper().strip()
    if t in PAT:
        return False
    b = num(row['book'])
    modern = row['county'] == 'Curry' and b is not None and 2012 <= b <= 2030
    if t in MTG or t in REL or t in ASG or t.startswith('REL'):
        return modern
    return True


def parse_tracker(fn):
    """Parse the read_resource text dump (tab-separated sheets) -> (agent emails, rows)."""
    txt = open(fn, encoding='utf-8').read()
    sheets = {}
    for m in re.finditer(r'## Sheet: (.+?) — .*?\n(.*?)(?=\n## Sheet: |\nFormulas:|\Z)', txt, re.S):
        sheets[m.group(1).strip()] = m.group(2).split('\n')
    if 'AGENTS' not in sheets or 'Tracker' not in sheets:
        sys.exit(f'tracker dump is missing AGENTS or Tracker sheet (found {list(sheets)})')
    emails = {}
    for line in sheets['AGENTS'][1:]:
        c = line.split('\t')
        if line.startswith('Curry') and 'Onsite' in line:
            break   # remote agents block ends where the onsite crews start
        if len(c) > 1 and c[0].strip() and '@' in c[1]:
            emails[c[0].strip()] = c[1].strip()
        elif len(c) > 0 and c[0].strip() and not c[0].startswith('['):
            emails.setdefault(c[0].strip(), '')
    emails.pop('Remote Agents', None)
    lines = sheets['Tracker']
    hi = next(i for i, l in enumerate(lines) if l.startswith('FA File #'))
    hdr = lines[hi].split('\t')
    rows = []
    for l in lines[hi + 1:]:
        c = l.split('\t')
        if len(c) > 5 and re.match(r'2M6ZNM', c[0]):
            rows.append(dict(zip(hdr, c)))
    return emails, rows


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--tracker', required=True)
    ap.add_argument('--ref', default='origin/main')
    ap.add_argument('--since')
    ap.add_argument('--extra', action='append', default=[], help='"Agent Name=email" for agents with no email on AGENTS')
    ap.add_argument('--out', default='/tmp/agent-daily')
    ap.add_argument('--top', type=int, default=5)
    A = ap.parse_args()
    os.makedirs(A.out, exist_ok=True)
    now = datetime.datetime.now(CT)
    if A.since:
        since = datetime.datetime.fromisoformat(A.since).replace(tzinfo=CT)
    else:   # previous weekday's 7:30 AM send
        d = now.date() - datetime.timedelta(days=1)
        while d.weekday() >= 5:
            d -= datetime.timedelta(days=1)
        since = datetime.datetime(d.year, d.month, d.day, 7, 30, tzinfo=CT)

    emails, trows = parse_tracker(A.tracker)
    for e in A.extra:
        k, v = e.split('=', 1)
        if not emails.get(k.strip()):
            emails[k.strip()] = v.strip()
    if len(trows) < 250:
        sys.exit(f'tracker has only {len(trows)} parcel rows; refusing to send')

    cur = catalog_at(A.ref)
    head = git('log', A.ref, '-1', '--format=%cI', '--', 'catalog/index.html').strip()
    old_sha, old_when = commit_before(A.ref, since)
    old = catalog_at(old_sha) if old_sha else {'docs': {}}
    P = {p[2]: p for p in cur['P']}

    need = collections.defaultdict(set)    # apn -> {(county, book, page)}
    users = collections.defaultdict(set)   # (county, book, page) -> {apn}
    here = os.path.dirname(os.path.abspath(__file__))
    for r in csv.DictReader(open(os.path.join(here, 'pull-index-slim.csv'), encoding='utf-8')):
        b, p = num(r['book']), num(r['page'])
        if b is None or p is None:
            continue
        k = (r['county'], b, p)
        users[k].add(r['apn'])
        if counts_toward(r):
            need[r['apn']].add(k)

    def onfile(docs):
        return {bp(n) for k, n, u in docs if k == 'Recorded doc' and bp(n)}

    def stats(apn):
        p = P.get(apn)
        docs = cur['docs'].get(apn, [])
        have = onfile(docs)
        n = need.get(apn, set())
        got = {k for k in n if (k[1], k[2]) in have}
        idx = [x for x in docs if x[0] == 'Index/abstract']
        src = p[6] if p else ''
        has_index = bool(idx) and not src.startswith('NO SOURCE')
        pct = len(got) / len(n) if n else 0.0
        return dict(apn=apn, need=len(n), got=len(got), left=len(n) - len(got), pct=pct, has_index=has_index,
                    src=src, recorded=sum(1 for x in docs if x[0] == 'Recorded doc'), idx=len(idx),
                    folder=p[9] if p and len(p) > 9 else '', sec=p[4] if p else '', owner=p[3] if p else '')

    def new_docs(apn):
        c = collections.Counter((k, n) for k, n, u in old['docs'].get(apn, []))
        out, seen = [], collections.Counter()
        names = set()
        for k, n, u in cur['docs'].get(apn, []):
            seen[(k, n)] += 1
            if k in ('Recorded doc', 'Index/abstract') and seen[(k, n)] > c[(k, n)] and n not in names:
                names.add(n)
                out.append((k, n, u))
        return out

    by_agent = collections.defaultdict(list)
    done_status = {}
    for r in trows:
        a = r.get('Agent', '').strip()
        apn = r.get('apn', '').strip()
        if not a or apn in HELD:
            continue
        st = ' '.join(r.get(k, '') for k in ('Status', 'In Review', 'Reviewed', 'Uploaded to Client') if r.get(k, '').strip().upper() != 'ASSIGNED').strip()
        done_status[apn] = st
        by_agent[a].append(r)
    agent_of = {r['apn'].strip(): r['Agent'].strip() for r in trows if r.get('Agent', '').strip()}

    sent, report = [], []
    report.append(f'Built {now:%a %m/%d/%Y %I:%M %p} CT. Catalog at {A.ref} last updated {head}; compared with {old_sha and old_sha[:7]} ({old_when}), the last update before {since:%a %m/%d %I:%M %p} CT.')
    stale_h = (now - datetime.datetime.fromisoformat(head).astimezone(CT)).total_seconds() / 3600 if head else 999

    for agent in sorted(by_agent):
        rows = by_agent[agent]
        first = agent.split()[0]
        st = [dict(stats(r['apn'].strip()), file=r['FA File #'].strip(), status=done_status.get(r['apn'].strip(), ''),
                   basecamp=r.get('Basecamp', '').strip(), county=r.get('county', '').strip(), owner_t=r.get('landowner', '').strip())
              for r in rows]
        open_ = [s for s in st if not s['status'] and s['apn'] not in PARCEL_NOTES]
        ready = sorted([s for s in open_ if s['has_index']], key=lambda s: (-s['pct'], s['left'], s['file'], s['apn']))
        blocked = [s for s in open_ if not s['has_index']]
        top = ready[:A.top]
        # files (FA file #) ranked by average completeness of their open parcels
        files = collections.defaultdict(list)
        for s in ready:
            files[s['file']].append(s)
        file_rank = sorted(files.items(), key=lambda kv: -sum(x['pct'] for x in kv[1]) / len(kv[1]))
        # new since last summary
        news = [(s, new_docs(s['apn'])) for s in st]
        news = [(s, n) for s, n in news if n]
        nnew = sum(len(n) for s, n in news)
        # overlap with other agents: shared sections, shared owners, shared pull-list documents
        mine = {s['apn'] for s in st}
        ov = collections.defaultdict(lambda: {'sec': set(), 'own': set(), 'docs': set(), 'their': set()})
        secs = collections.defaultdict(set); owns = collections.defaultdict(set)
        for apn, p in P.items():
            secs[p[4]].add(apn); owns[p[3].strip().upper()].add(apn)
        for s in st:
            for o in secs.get(s['sec'], ()):
                a2 = agent_of.get(o)
                if a2 and a2 != agent:
                    ov[a2]['sec'].add(s['sec']); ov[a2]['their'].add(o)
            for o in owns.get(s['owner'].strip().upper(), ()):
                a2 = agent_of.get(o)
                if a2 and a2 != agent:
                    ov[a2]['own'].add(s['owner']); ov[a2]['their'].add(o)
            for k in need.get(s['apn'], ()):
                for o in users.get(k, ()):
                    a2 = agent_of.get(o)
                    if a2 and a2 != agent and o not in mine:
                        ov[a2]['docs'].add(k); ov[a2]['their'].add(o)
        ovl = sorted(ov.items(), key=lambda kv: (-(len(kv[1]['docs']) + 20 * len(kv[1]['sec']) + 20 * len(kv[1]['own'])), kv[0]))
        ovl = [kv for kv in ovl if kv[1]['sec'] or kv[1]['own'] or len(kv[1]['docs']) >= 5][:4]

        e = html.escape
        H = [f'<p>Good morning {e(first)},</p>']
        H.append(f'<p>Here is your FAT NM summary for {now:%A, %B %-d}. You have {len(st)} parcel{"s" if len(st) != 1 else ""} on {len({s["file"] for s in st})} file{"s" if len({s["file"] for s in st}) != 1 else ""}.'
                 + (f' {len(st) - len(open_)} {"is" if len(st) - len(open_) == 1 else "are"} on hold or already marked on the tracker.' if len(st) != len(open_) else '') + '</p>')
        H.append('<p><b>Suggested starting points.</b> I recommend starting with these parcels, since they are the most complete (the share of the documents on your pull list that are already in the parcel folder):</p>')
        if top:
            H.append('<ol>')
            for s in top:
                link = f' (<a href="{e(s["folder"])}">open folder</a>)' if s['folder'] else ''
                H.append(f'<li><b>{e(s["apn"])}</b>, file {e(s["file"])}, {e(s["owner_t"] or s["owner"])}, {e(s["sec"])}: '
                         f'{s["got"]} of {s["need"]} documents on file ({round(100 * s["pct"])}%){link}</li>')
            H.append('</ol>')
            H.append('<p>If you have already turned one of these in for review, just move on to the next one.</p>')
            if file_rank:
                fr = ', '.join(f'{f} ({len(v)} parcel{"s" if len(v) != 1 else ""})' for f, v in file_rank[:3])
                H.append(f'<p>Your most complete files overall: {e(fr)}.</p>')
        else:
            H.append('<p>None of your open parcels has an index or abstract on file yet, so none are ready to start yet. See the list below.</p>')
        H.append(f'<p><b>New since the last summary</b> ({since:%a %m/%d %I:%M %p} CT):</p>')
        if news:
            H.append('<ul>')
            for s, n in sorted(news, key=lambda x: -len(x[1])):
                names = [x[1] for x in n]
                shown = ', '.join(e(x) for x in names[:8]) + (f' and {len(names) - 8} more' if len(names) > 8 else '')
                link = f' (<a href="{e(s["folder"])}">folder</a>)' if s['folder'] else ''
                H.append(f'<li>{e(s["apn"])} ({e(s["file"])}): {len(n)} new file{"s" if len(n) != 1 else ""}: {shown}{link}</li>')
            H.append('</ul>')
        else:
            H.append('<p>No new documents or index pages came into your parcel folders since the last summary.</p>')
        if ovl:
            H.append('<p><b>Agents working overlapping title.</b> You may want to reach out to them, since you may be running some of the same chain:</p><ul>')
            for a2, v in ovl:
                bits = []
                if v['sec']:
                    bits.append('same section ' + ', '.join(sorted(v['sec'])[:4]))
                if v['own']:
                    bits.append('same owner ' + ', '.join(sorted(v['own'])[:3]))
                if v['docs']:
                    bits.append(f'{len(v["docs"])} documents on both of your pull lists')
                mail = emails.get(a2, '')
                H.append(f'<li>{e(a2)}{" (" + e(mail) + ")" if mail else ""}: {e("; ".join(bits))}</li>')
            H.append('</ul>')
        if blocked or any(s['apn'] in PARCEL_NOTES for s in st):
            H.append('<p><b>Still waiting on a source</b> (no index or abstract on file yet, so these are probably best saved for later):</p><ul>')
            for s in st:
                if s['apn'] in PARCEL_NOTES:
                    H.append(f'<li>{e(s["apn"])} ({e(s["file"])}): {e(PARCEL_NOTES[s["apn"]])}</li>')
            for s in blocked:
                H.append(f'<li>{e(s["apn"])} ({e(s["file"])}, {e(s["sec"])}): no index or abstract found for this section yet</li>')
            H.append('</ul>')
        quay = ' Quay court and probate records come through Basecamp requests, the same as other document requests.' if any(s['county'] == 'Quay' for s in st) else ''
        H.append(f'<p>If you have any questions, please reach out to Charlie or Stephanie (cc\'d).{quay}</p>')
        H.append('<p>These summaries will continue until most of your files are complete. If you would like to keep getting them after that, just let me know.</p>')
        H.append('<p>Thanks,<br>Jon</p>')
        if stale_h > 20:
            H.append(f'<p><i>Note: document status is as of {datetime.datetime.fromisoformat(head).astimezone(CT):%a %m/%d %I:%M %p} CT.</i></p>')
        body = '\n'.join(H)
        to = emails.get(agent, '')
        sent.append(dict(agent=agent, to=to, cc=CC, subject=f'FAT NM daily summary for {now:%a %m/%d}: {first}', html=body,
                         top=[s['apn'] for s in top], new=nnew, nothing_new=not news))
        report.append(f'{agent:<16} {to or "NO EMAIL":<34} parcels {len(st):>2} open {len(open_):>2} ready {len(ready):>2} blocked {len(blocked):>2} new files {nnew:>3} overlaps {len(ovl)}')
    missing = [x['agent'] for x in sent if not x['to']]
    if missing:
        report.append('NO EMAIL (will not be sent): ' + ', '.join(missing))
    json.dump(sent, open(os.path.join(A.out, 'emails.json'), 'w'), indent=1)
    open(os.path.join(A.out, 'report.txt'), 'w').write('\n'.join(report) + '\n')
    print('\n'.join(report))


if __name__ == '__main__':
    main()
