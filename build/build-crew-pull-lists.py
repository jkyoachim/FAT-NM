# build-crew-pull-lists.py - daily rebuild of "FAT NM - Crew pull lists by priority (current).xlsx"
# Runs on the machine that runs the hourly upload scan (JONDESK now, LT04 later). Read-only on everything except:
#   - the output workbook (replaced; crew marks carried forward),
#   - a dated backup of the previous output in Pending Parcels...\Archive\Crew pull list backups\ (last 15 kept),
#   - Hourly scan\Crew pull lists - build log (auto).csv and crew-pull-lists-last-counts.json.
# Usage: py build-crew-pull-lists.py [--root "<NM library root>"] [--site "<fat-nm-site clone>"] [--dry-run]
import json,re,sys,os,collections,openpyxl,datetime,csv,shutil,argparse,glob,tempfile,traceback
from openpyxl import Workbook
from openpyxl.styles import Font,PatternFill,Alignment,Border,Side
ap=argparse.ArgumentParser()
ap.add_argument('--root',default=os.environ.get('FAT_NM_ROOT') or os.path.expanduser(r'~\Vanguard Real Estate Solutions\Vanguard Corporate - Documents (1)\Projects\FAT - First American Title\FAT-NM-Title1 - New Mexico'))
ap.add_argument('--site',default=os.environ.get('FAT_NM_SITE') or os.path.expanduser(r'~\fat-nm-site'))
ap.add_argument('--dry-run',action='store_true')
A=ap.parse_args()
ROOT=A.root; SD=os.path.join(ROOT,'Shared Documents')
PEND=os.path.join(SD,'Pending Parcels - Pull List & Catalogue (2026-11-17)')
HS=os.path.join(PEND,'Hourly scan'); ARCH=os.path.join(PEND,'Archive')
OUTNAME='FAT NM - Crew pull lists by priority (current).xlsx'; OUT=os.path.join(PEND,OUTNAME)
LOG=os.path.join(HS,'Crew pull lists - build log (auto).csv'); LASTC=os.path.join(HS,'crew-pull-lists-last-counts.json')
NOW=datetime.datetime.now()
def log(status,note):
    new=not os.path.exists(LOG)
    with open(LOG,'a',newline='',encoding='utf-8') as f:
        w=csv.writer(f)
        if new: w.writerow(['run','status','note'])
        w.writerow([NOW.strftime('%Y-%m-%d %H:%M'),status,note])
    print(status,note)
def need(path,what):
    if not os.path.exists(path): raise SystemExit(log('FAILED',f'missing {what}: {path}'))
    return path
# ---- inputs
html=open(need(os.path.join(A.site,'pull-list','index.html'),'site pull list'),encoding='utf-8').read()
d=json.loads(re.search(r'<script id="data" type="application/json">(.*?)</script>',html,re.S).group(1).replace('<\\/','</'))
P=d['P']; N=d['notes']; C=d['cats']
ONF=need(os.path.join(HS,'On file status (auto).csv'),'On file status CSV')
onf=[]
with open(ONF,encoding='utf-8-sig') as f:
    for x in csv.DictReader(f): onf.append({k.strip().strip('"'):v for k,v in x.items()})
ONF_TIME=datetime.datetime.fromtimestamp(os.path.getmtime(ONF))
_tn='Site List - Linked Tracker - Additional Parcels.xlsx'
trk=[p_ for p_ in (os.path.join(ROOT,'- Management','Trackers',_tn),os.path.join(SD,'- Management','Trackers',_tn)) if os.path.exists(p_)] or glob.glob(os.path.join(ROOT,'**',_tn),recursive=True)
trk=[t for t in trk if 'Archive' not in t and 'STALE' not in t.upper()]
tr={}
if trk:
    wbt=openpyxl.load_workbook(trk[0],read_only=True,data_only=True)
    wst=wbt['Tracker'] if 'Tracker' in wbt.sheetnames else wbt.worksheets[2]
    for c in wst.iter_rows(values_only=True):
        c=[('' if v is None else str(v)) for v in c]
        if len(c)>9 and re.match(r'2M6ZNM',c[0]): tr[c[2].strip()]=dict(file=c[0],agent=c[1],owner=c[4],legal=c[5],county=c[6],due=c[8],boots=c[9])
CATALOGUE=need(os.path.join(ARCH,'FAT NM Pending Parcels - Pull List & Document Catalogue (2026-11-17).xlsx'),'catalogue')
_cn='FAT NM - Missing index pages for Collin (2026-11-19).xlsx'
COLLIN=need(os.path.join(PEND,_cn) if os.path.exists(os.path.join(PEND,_cn)) else os.path.join(ARCH,_cn),'Collin index list')
LOOSE=os.path.join(HS,'Quay 201 loose match (2026-11-30).csv')
# ---- crew marks from the current output (carried forward by county + book + page + doc type)
marks={}; idxmarks={}
if os.path.exists(OUT):
    try:
        wo=openpyxl.load_workbook(OUT,read_only=True)
        for sh in wo.sheetnames:
            if ' - by priority' not in sh: continue
            cty=sh.split(' - ')[0]; hdrrow=None
            for row in wo[sh].iter_rows(values_only=True):
                row=list(row)+['']*20
                if row[0]=='Priority': hdrrow=row; continue
                if not hdrrow or not (isinstance(row[1],int)): continue
                if hdrrow[2]=='Doc type':
                    pulled,notes=row[16],row[17]
                    if pulled not in (None,'') or notes not in (None,''):
                        marks[(cty,str(row[3]),str(row[4]),str(row[2]))]=(pulled,notes,row[0],row[10])
                else:
                    pulled,notes=row[10],row[11]
                    if pulled not in (None,'') or notes not in (None,''):
                        idxmarks[(cty,str(row[2]),str(row[4]))]=(pulled,notes,row[0])
    except Exception as e:
        raise SystemExit(log('FAILED',f'could not read crew marks from the current workbook ({e}); nothing overwritten'))
def n(x):
    x=str(x or '').strip(); m=re.fullmatch(r'0*(\d+)',x); return m.group(1) if m else x.upper()
def bn(x):
    m=re.match(r'\d+',str(x)); return int(m.group()) if m else 10**9
docs=collections.defaultdict(set); ia=collections.defaultdict(list); anyc=collections.defaultdict(set)
for r in onf:
    if r['kind']=='Documents' and r['book'] and r['page']:
        docs[r['apn']].add((n(r['book']),n(r['page']))); anyc[(r['county'],n(r['book']),n(r['page']))].add(r['apn'])
    elif r['kind']=='Indexes & Abstracts': ia[r['apn']].append(r['name'])
agent=lambda a:(tr.get(a,{}).get('agent') or '').strip()
due=lambda a:tr.get(a,{}).get('due','')
SUSP={'R910377'}
FIX={('Curry','115','426'):'0115-0425 WD',('Curry','166','806'):'0165-0806 WD',('Curry','23','231'):'0023-0230 OGL'}
# ---------- items for the 42 listed parcels
items={}  # key -> dict
for r in d['R']:
    p=P[r[0]]
    if not (r[14]=='p' and not r[13]): continue
    if str(r[4]).strip() in ('','0'): continue
    k=(p[0],n(r[4]),n(r[5]))
    it=items.setdefault(k,dict(county=p[0],type=r[3],book=r[4],page=r[5],dated=r[6],rec=r[7],gor=r[8],gee=r[9],cat=C[r[2]],note=N[r[12]] if r[12] else '',apns={}))
    it['apns'][p[2]]=('starter' if p[11].startswith('Starter') else 'next')
# per parcel remaining counts
left=collections.Counter()
for k,it in items.items():
    for a in it['apns']: left[a]+=1
out={'Quay':[], 'Curry':[]}
def add(county,prio,label,it,primary,others,flag=''):
    out[county].append(dict(prio=prio,label=label,primary=primary,others=others,flag=flag,**{k:v for k,v in it.items() if k!='apns'}))
excluded=collections.Counter()
for k,it in items.items():
    apns=set(it['apns'])
    if apns<=SUSP: excluded['R910377 only']+=1; continue
    apns-=SUSP
    county=it['county']
    if county=='Quay':
        st=[a for a in apns if it['apns'][a]=='starter']
        if st: prio,lab,pool='P1','Starter parcels',st
        else: prio,lab,pool='P3','Next-round parcels',list(apns)
    else:
        prio,lab,pool='P1','Courthouse pulls - starter and next-round parcels',list(apns)
    # primary: in P1 fewest left first; P3 heaviest first
    pool.sort(key=lambda a:((left[a] if prio=='P1' else -left[a]),a))
    prim=pool[0]; others=sorted(apns-{prim})
    flag=''
    if k in FIX: flag=f"CHECK FIRST: crew uploaded {FIX[k]} to 04 - Incoming\\02 - Curry County on 11/24-25. Probably this document under a misread number. Only pull if that file is not it."
    if 'R910377' in it['apns'] and others is not None: flag=(flag+' ' if flag else '')+('Also listed for R910377, but that sheet is the wrong section; needed here for '+prim+'.')
    add(county,prio,lab,it,prim,others,flag)
# ---------- Curry P2: pre-1986 docs for the other Curry parcels
listed={p[2] for p in P}
cat=openpyxl.load_workbook(CATALOGUE,read_only=True)['Pull List']
def yr(s):
    m=re.search(r'(\d{4})\s*$',str(s or '')); return int(m.group(1)) if m else None
p2={}; p2skip=collections.Counter()
for r in cat.iter_rows(min_row=2,values_only=True):
    county,fa,apn,owner,sec,qt,i,catg,typ,book,page,dated,rec,gor,gee=r[:15]
    if county!='Curry' or apn in listed: continue
    if str(book or '').strip() in ('','0') or not str(page or '').strip(): p2skip['no book/page']+=1; continue
    y=yr(rec) or yr(dated)
    if y is None or y>=1986: continue
    bk,pg=n(book),n(page)
    if (bk,pg) in docs[apn]: p2skip['on file in parcel']+=1; continue
    if catg in ('Mortgage / lien','Release'): p2skip['old mortgage/release (30-yr rule)']+=1; continue
    if anyc.get(('Curry',bk,pg)): p2skip['on file in another parcel (copy in)']+=1; continue
    k=('Curry',bk,pg)
    it=p2.setdefault(k,dict(county='Curry',type=typ,book=book,page=page,dated=dated,rec=rec,gor=gor,gee=gee,cat=catg,note='',apns=set()))
    it['apns'].add(apn)
left2=collections.Counter(a for it in p2.values() for a in it['apns'])
for k,it in p2.items():
    pool=sorted(it['apns'],key=lambda a:(left2[a],a))
    add('Curry','P2','Pre-1986 documents - other Curry parcels',it,pool[0],pool[1:])
# ---------- index requests
idx=[]
def iareq(county,prio,label,str_,q,apn,owner,fa,what,note):
    idx.append(dict(county=county,prio=prio,label=label,str=str_,q=q,apn=apn,owner=owner,fa=fa,what=what,note=note))
iareq('Quay','P2','Section 18 index for R910377','S18-T6N-R31E','All (NE/4, NW/4, SE/4, SW/4)','R910377','Rush Farms, Inc','2M6ZNMM2','Tract (S-T-R) index, patent to present, hand-copied into a Run-Sheet workbook named R910377','The R910377 workbook we have is a copy of R910382 (Section 17). No Section 18 index exists anywhere on the drive. Agent Gail Sams.')
cw=openpyxl.load_workbook(COLLIN,read_only=True)
quay_ok=[]
for tab in ('Quay - Shoe L (Jim)','Quay - other files'):
    for r in cw[tab].iter_rows(values_only=True):
        if not r or not isinstance(r[0],int): continue
        _,strr,q,apn,owner,fa,legal,have,what=r[:9]; note=r[9] if len(r)>9 else ''
        have_now=[x for x in ia.get(apn,[]) if re.search(r'index|run-?sheet',x,re.I) and apn.lower() in x.lower()]
        if have_now: quay_ok.append((apn,have_now[0])); continue
        iareq('Quay','P4','Index pages - Quay parcels with no source',strr,q,apn,owner,fa,'Tract (S-T-R) index for the quarter(s) listed, patent to present (hand copy)',note or '')
iareq('Quay','P4','Index pages - Quay parcels with no source','S05-T8N-R33E','Lot 9, SE/4, S2SW/4','R007299','Mackechnie Tom','2M6ZNM47','Tract (S-T-R) index, patent to 2006','The R007299-INDEX workbook on file is Section 6, T5N-R30E (another tract). R007299 needs its own Section 5, T8N-R33E index. Not yet assigned to an agent.')
curry_ok=[]
for r in cw['Curry'].iter_rows(values_only=True):
    if not r or not isinstance(r[0],int): continue
    _,strr,q,apn,owner,fa,legal,have,what,note=r[:10]
    if not str(note).startswith(('Priority','No abstract')): continue
    have_idx=[x for x in ia.get(apn,[]) if 'index' in x.lower()]
    if have_idx and not any('INCOMPLETE' in x.upper() for x in have_idx): curry_ok.append((apn,have_idx[0])); continue
    if have_idx: note=f"An incomplete index is on file ({have_idx[0]}); pull the full pages. "+str(note)
    iareq('Curry','P3','Clerk index pages - Curry parcels whose abstract misses the patent',strr,q,apn,owner,fa,'Clerk index pages for the quarter(s) listed, patent to 1980',note)
st=dict(excluded=excluded,p2skip=p2skip,quay_ok=quay_ok,curry_ok=curry_ok)
# FA rules pass (Mikaela 10/21/2026) + loose-match results. exec'd inside prio2.py
import csv as _csv
OIL=re.compile(r'TEXACO|EXXON|SHELL|SOHIO|GRIFFIN|BAKER & TAYLOR|INTERMOUNTAIN|OHIO OIL|JONES ROBINSON|HUMBLE|AMOCO|AMACO|PHILLIPS|GULF|SINCLAIR|CITIES SERVICE|\bOIL\b|PETROL|ROYALTY|DRILLING|O\.? ?& ?G\.? CO|EXPLORATION|OPERATING|ENERGY|RESOURCES|PRODUCTION CO|AMOCO|MOBIL|CONOCO|ATLANTIC RICH|PAN AMERICAN|STANOLIND|CONTINENTAL OIL|MAGNOLIA|SKELLY|TEXAS CO',re.I)
LEND=re.compile(r'\bFLB\b|INTERMEDIATE|PROD\.? CREDIT|LAND BANK|FEDERAL FARM|FED FARM|FARM MTG|LIFE INS|INSURANCE|\bBANK\b|\bBK\b|INV\.? CO|INVESTMENT|A\.O\.U\.W|GRAND LODGE|CREDIT|SAVINGS|LOAN|\bFCS\b|FLCA|FARMERS HOME|FARM SECURITY|\bL\.? ?B\.? ?C\.?\b|LAND BANK COMM|SUNWEST|NORWEST|WELLS FARGO|INTERBANK|USDA|FSA\b|MORTGAGE',re.I)
STOP=set('ET UX AL VIR THE INC CO AND TRUST TRUSTEE ESTATE MRS MR JR SR HIS WIFE HUSBAND H/W LLC LTD CORP COMPANY OF FOR DEC DECEASED HEIRS ETAL ETUX REV LIVING FAMILY UNKNOWN NONE STATE STATES UNITED USA COUNTY QUAY CURRY NEW MEXICO'.split())
def toks(s):
    return {t for t in re.findall(r"[A-Z][A-Z'\-]{2,}",str(s or '').upper()) if t not in STOP}
MTGT={'MTG','AMORT. MTG','AMTG','A MTG',"MTG'",'AMGT','MIG','MME','MOD','AMT','SUB','FIN','UCC','DT','DOT','MORTGAGE'}
RELT={'REL','RELEASE','RR','RLI','REL MISC','SAT','SATISFACTION'}
ASGT={'ASG','ASSIGNMENT','ASSN','ASSIGN','A/OGL','ASG OGL','ALS','AGN','ASN'}
OGLT={'OGL','O&G','REN','REL O&G','REL OGL'}
MDT={'MD','SMD','MINERAL DEED'}
COURT=('C. Court',)
DEEDCAT=('Conveyance / vesting','Patent')
CUT=datetime.date(2011,11,30)
def year_of(it):
    for f in ('rec','dated'):
        m=re.search(r'(\d{1,2})/(\d{1,2})/(\d{4})',str(it.get(f) or ''))
        if m: return datetime.date(int(m.group(3)),int(m.group(1)),int(m.group(2)))
    b=re.sub(r'\D','',str(it['book']))
    if len(b)>=8 and b[:2] in ('19','20'): return datetime.date(int(b[:4]),1,1)
    if it['county']=='Curry' and re.fullmatch(r'20\d\d',str(it['book']).strip()): return datetime.date(int(str(it['book']).strip()),1,1)
    return None  # Quay book/page: all pre-2005
def is_old(it):
    y=year_of(it); return True if y is None else y<CUT
# ---- chain names and oil-side / lender-side names per parcel
chain=collections.defaultdict(set); oilside=collections.defaultdict(set); lendside=collections.defaultdict(set)
def note_party(apn,typ,catg,gor,gee):
    T=str(typ or '').upper().strip()
    if catg in DEEDCAT and T not in MDT: chain[apn]|=toks(gor)|toks(gee)
    og,oe=OIL.search(str(gor or '')),OIL.search(str(gee or ''))
    if og: oilside[apn]|=toks(gor)
    if oe: oilside[apn]|=toks(gee)
    if T in OGLT and not og: oilside[apn]|=toks(gee)
    if T in ('A/OGL','ASG OGL','ALS') or (T in ASGT and (og or oe)): oilside[apn]|=toks(gor)|toks(gee)
    if T in MTGT or LEND.search(str(gee or '')): lendside[apn]|=toks(gee)
for r in d['R']:
    note_party(P[r[0]][2],r[3],C[r[2]],r[8],r[9])
cat2=openpyxl.load_workbook(CATALOGUE,read_only=True)['Pull List']
for r in cat2.iter_rows(min_row=2,values_only=True):
    if r[2]: note_party(r[2],r[8],r[7],r[13],r[14])
def classify(it):
    """returns (action, group, reason). action: keep / drop / split ; reason text"""
    T=str(it['type'] or '').upper().strip(); gor=str(it['gor'] or ''); gee=str(it['gee'] or '')
    apns=[it['primary']]+list(it['others'])
    ch=set().union(*[chain[a] for a in apns]); oils=set().union(*[oilside[a] for a in apns]); lends=set().union(*[lendside[a] for a in apns])
    old=is_old(it)
    court = T in ('COURT','CIVIL','CV','PROBATE','PRO','PROB','PC','PCR','ORDER','DISTRICT COURT','LIS PENDENS','LIS PENDES','CIVIL DC','HEIRSHIP') or (T=='DC' and re.search(r'#|CV',str(it['book']),re.I)) or 'cv' in str(it['book']).lower()
    if court: return ('keep','court','')
    oilp=OIL.search(gor) or OIL.search(gee); lendp=LEND.search(gor) or LEND.search(gee)
    # assignments
    if T in ASGT or ('ASSIGN' in T):
        if old: return ('drop','Assignment','Assignment of an oil and gas lease or of an old mortgage. FA does not need O&G lease assignments, or anything on mortgages over 15 years old.')
        return ('keep','','')
    # releases
    if T in RELT or T.startswith('REL') or T=='RR':
        lendrel = LEND.search(gor) or T=='RLI' or (not OIL.search(gor) and (toks(gor)&lends) and not (toks(gor)&oils))
        if T in ('REL O&G','REL OGL') or OIL.search(gor) or ((toks(gor)&oils) and not lendrel):
            if gee.strip() and ch and not (toks(gee)&ch): return ('split','ogl','Release of an oil and gas lease, but the lessor named is not in the surface chain we have.')
            return ('keep','oglrel','')
        if lendrel:
            if old: return ('drop','Mortgage release','Release of a mortgage over 15 years old. FA does not need released mortgages over 15 years old or their releases.')
            return ('keep','','')
        if 'Atty' in gor or 'vs' in gee.lower(): return ('keep','','')
        if old: return ('keep','relcheck','CHECK FIRST: we cannot tell from the index whether this releases an oil and gas lease (needed) or an old mortgage (not needed). Pull only if it releases an oil and gas lease.')
        return ('keep','','')
    # mortgages
    if T in MTGT or 'MTG' in T or (T in ('MISC','MSIC','MIS','AGT','AGR') and LEND.search(gor+' '+gee) and not oilp):
        if T in ('AMGT',) and oilp: pass  # mislabeled lease, fall through
        elif old: return ('drop','Mortgage','Mortgage over 15 years old. FA does not need it if it was released. Pull it only if no release shows on the index.')
        else: return ('keep','','')
    # oil and gas leases
    if T in OGLT or T in ('LSE',) and False or ((T in ('MISC','MSIC','MIS','AMGT','AGT','AGR')) and OIL.search(gee) and not OIL.search(gor)):
        if OIL.search(gor) and T in ('O&G',):  # O&G recorded by oil co to owner = release
            if gee.strip() and ch and not (toks(gee)&ch): return ('split','ogl','Release of an oil and gas lease, but the lessor named is not in the surface chain we have.')
            return ('keep','oglrel','')
        if not gor.strip() or not ch: return ('keep','ogl?','Oil and gas lease. Lessor not shown on our list; pull it if the lessor is a surface owner in the chain.')
        if toks(gor)&ch: return ('keep','ogl','')
        return ('split','ogl','Oil and gas lease signed by someone who is not in the surface chain we have (probably a mineral owner after a severance). FA does not need it unless the lessor owned the surface.')
    if T in MDT:
        if gor.strip() and ch and not (toks(gor)&ch): return ('split','md','Mineral deed by someone not in the surface chain we have. FA only needs the first severance out of the surface chain, not later mineral deeds.')
        return ('keep','','')
    if T in ('MISC','MSIC','MIS') and OIL.search(gor) and OIL.search(gee):
        return ('drop','Assignment','Oil company to oil company document (assignment or similar). FA does not need these.')
    return ('keep','','')
# ---- loose match (Quay 201)
LM={}
def lkey(item):
    s=item.split(' ')[0] if not item.startswith('inst') else item.split(' ')[1]
    if item.startswith('inst'):
        return ('inst',re.sub(r'\D','',s)[-8:])
    b,_,pg=s.partition('/'); m=re.match(r'\d+',pg)
    return (n(b),m.group() if m else pg.upper())
for x in (_csv.DictReader(open(LOOSE,encoding='utf-8-sig')) if os.path.exists(LOOSE) else []):
    k=lkey(x['Item']); e=LM.setdefault(k,dict(item=x['Item'],own=[],rng=[],pos=[]))
    if x['Result']=='FOUND':
        if '02 - Curry' in x['RelPath']: continue
        (e['rng'] if x['HowMatched'].startswith('inside range') else e['own']).append(x['RelPath'])
    elif x['Result']=='POSSIBLE' and '02 - Curry' not in x['RelPath']: e['pos'].append((x['RelPath'],x['HowMatched']))
def itkey(it):
    b=re.sub(r'\D','',str(it['book']))
    if len(b)>=8: return ('inst',b[-8:])
    m=re.match(r'\d+',str(it['page'])); mb=re.search(r'\d+',str(it['book']))
    return (n(mb.group()) if mb else n(it['book']),m.group() if m else n(it['page']))
def short(p):
    p=p.replace('Shared Documents\\','')
    return p if len(p)<140 else '...'+p[-137:]
def best(paths):
    pr=sorted(paths,key=lambda p:(('Mays archived' in p),('Archive' in p),len(p)))
    return pr[0]
leftoff=[]; agentref=[]; foundl=[]; lmstat=collections.Counter(); rulestat=collections.Counter()
OLDC={c:collections.Counter(it['prio'] for it in out[c]) for c in out}
for county in out:
    keep=[]
    for it in out[county]:
        fl=[]
        if county=='Quay':
            e=LM.get(itkey(it))
            if e and e['own']:
                foundl.append(dict(it,where=short(best(e['own'])),nfiles=len(e['own']))); lmstat['found']+=1; continue
            if e and e['rng']:
                fl.append('CHECK FIRST: this page should be inside the whole-book scan '+short(best(e['rng']))+'. Use that scan if the page is there.'); lmstat['range']+=1
            elif e and e['pos']:
                pth,how=e['pos'][0]; fl.append(f'CHECK FIRST: a file one page off is on SharePoint ({how.split(" in file name")[0]}): {short(pth)}. Open it; if it is this document, no pull needed.'); lmstat['possible']+=1
        if county=='Curry' and itkey(it)==('166','806'):
            foundl.append(dict(it,where='Filed 11/30 1:37 PM in the 1185019264396 Documents folder (0166-0806 WD)',nfiles=1)); continue
        act,grp,why=classify(it)
        rulestat[(county,act,grp)]+=1
        if act=='drop':
            leftoff.append(dict(it,reason=why,rgroup=grp)); continue
        if act=='split':
            # Jon 11/30: outside-chain O&G is outside the scope of work; crews do not pull it. Agents get it as reference only.
            agentref.append(dict(it,reason=why)); continue
        if why: fl.append(why)
        if grp=='court' and county=='Quay': fl.append('Court or probate record: Colin says these are being requested through Basecamp. Check Basecamp before pulling.')
        if str(it['type']).upper().strip() in ('PAT','PATENT') : fl.append('The GLO copy of this patent was filed in the parcel folder 11/3 if one exists; pull the county copy only if the GLO copy is missing.')
        if fl: it['flag']=' '.join(x for x in [it['flag']]+fl if x)
        keep.append(it)
    out[county]=keep
newleft=collections.Counter(a for c in out for it in out[c] for a in [it['primary']]+list(it['others']))
left=newleft; left2=newleft
NEWC={c:collections.Counter(it['prio'] for it in out[c]) for c in out}

# ---------- write
wb=Workbook(); ws=wb.active; ws.title='Summary'
H=Font(bold=True,color='FFFFFF'); HF=PatternFill('solid',fgColor='1F4E78')
PF={'P1':'C6E0B4','P2':'FFE699','P3':'BDD7EE','P4':'E2E2E2','P5':'F8CBAD'}
YF=PatternFill('solid',fgColor='FFF2CC')
cols=['Priority','#','Doc type','Book','Page','Dated','Recorded','Grantor','Grantee','Category','For parcel','Agent','Due week','Parcel docs left','Also needed for','Note / flag','Pulled? (Y/N)','Crew notes']
widths=[8,5,9,7,7,11,11,30,30,15,15,15,10,9,30,60,9,25]
icols=['Priority','#','S-T-R','Quarter call(s)','For parcel','Owner','FA file','Agent','What to pull','Note','Pulled? (Y/N)','Crew notes']
iw=[8,5,14,22,14,26,11,15,45,60,9,25]
counts={}
def sect(w,text,prio):
    w.append([text]); c=w.cell(row=w.max_row,column=1); c.font=Font(bold=True,size=12)
    for i in range(1,len(cols)+1): w.cell(row=w.max_row,column=i).fill=PatternFill('solid',fgColor=PF[prio])
def hdr(w,cs):
    w.append(cs)
    for c in w[w.max_row]: c.font=H; c.fill=HF; c.alignment=Alignment(wrap_text=True)
crew={'Quay':'Colin','Curry':'Hanna'}
for county in ('Quay','Curry'):
    w=wb.create_sheet(f'{county} - by priority ({crew[county]})')
    for i,wd in enumerate(widths): w.column_dimensions[openpyxl.utils.get_column_letter(i+1)].width=wd
    w.append([f'{county} County pull list by priority, for {crew[county]} (rebuilt {NOW:%a %m/%d/%Y %I:%M %p}, from SharePoint as of {ONF_TIME:%m/%d %I:%M %p}). Rebuilt every weekday morning; your Pulled? and Crew notes entries carry over. Work top to bottom. Yellow notes say CHECK FIRST where the document may already be on SharePoint or may not be needed; one copy covers every parcel listed on the row. Name each copy by book and page, e.g. 0011-0566 WD.pdf.'])
    w.cell(row=1,column=1).font=Font(bold=True,size=13)
    groups=collections.OrderedDict()
    for it in out[county]: groups.setdefault(it['prio'],[]).append(it)
    for it in idx:
        if it['county']==county: groups.setdefault(it['prio'],[])
    for prio in sorted(groups):
        docsg=groups[prio]; ix=[x for x in idx if x['county']==county and x['prio']==prio]
        label=(docsg[0]['label'] if docsg else ix[0]['label'])
        w.append([])
        sect(w,f'{prio} - {label}  ({len(docsg) if docsg else len(ix)} {"documents" if docsg else "index requests"})',prio)
        counts[(county,prio)]=(label,len(docsg) if docsg else len(ix),'docs' if docsg else 'index')
        if docsg:
            hdr(w,cols)
            if prio=='P3' and county=='Quay': keyf=lambda it:(-left[it['primary']],it['primary'],bn(it['book']),bn(it['page']))
            elif prio=='P2': keyf=lambda it:(left2[it['primary']],it['primary'],bn(it['book']),bn(it['page']))
            else: keyf=lambda it:(left[it['primary']],it['primary'],bn(it['book']),bn(it['page']))
            docsg.sort(key=keyf)
            for i,it in enumerate(docsg,1):
                pl=left2[it['primary']] if prio=='P2' else left[it['primary']]
                also=', '.join(f"{a} ({agent(a)})" for a in it['others'])
                note=' '.join(x for x in [it['flag'],it['note']] if x)
                mk=marks.pop((county,str(it['book']),str(it['page']),str(it['type'])),None)
                w.append([prio,i,it['type'],it['book'],it['page'],it['dated'],it['rec'],it['gor'],it['gee'],it['cat'],it['primary'],agent(it['primary']),due(it['primary']),pl,also,note,mk[0] if mk else '',mk[1] if mk else ''])
                for c in w[w.max_row]: c.alignment=Alignment(wrap_text=True,vertical='top')
                if it['flag']: w.cell(row=w.max_row,column=16).fill=YF
        else:
            hdr(w,icols)
            for i,x in enumerate(sorted(ix,key=lambda x:(x['str'][4:],x['str'])),1):
                mk=idxmarks.pop((county,str(x['str']),str(x['apn'])),None)
                w.append([prio,i,x['str'],x['q'],x['apn'],x['owner'],x['fa'],agent(x['apn']) or '(not assigned)',x['what'],x['note'],mk[0] if mk else '',mk[1] if mk else ''])
                for c in w[w.max_row]: c.alignment=Alignment(wrap_text=True,vertical='top')
    w.freeze_panes='A2'
ws.column_dimensions['A'].width=12; ws.column_dimensions['B'].width=60; ws.column_dimensions['C'].width=12; ws.column_dimensions['D'].width=70
ws.append([f'FAT NM - crew pull lists by priority (rebuilt {NOW:%a %m/%d/%Y %I:%M %p})']); ws['A1'].font=Font(bold=True,size=14)
ws.append([f'Rebuilt automatically every weekday morning from what is on SharePoint (hourly upload scan, status as of {ONF_TIME:%m/%d/%Y %I:%M %p}) and the Tracker (agents, due weeks). Documents filed since the last build drop off. Pulled? and Crew notes entries are carried over to the same document on the next build. Quay goes to Colin, Curry to Hanna. First American copy rules applied since 11/30/2026.'])
ws.append([])
hdr(ws,['Priority','What','Count','How it is sorted'])
SORT={('Quay','P1'):'Parcels with the fewest documents left first, then book and page.',
      ('Quay','P2'):'One section index.',
      ('Quay','P3'):'Parcels with the most documents left first (the next-round parcels furthest behind: the Downey and Rush parcels, R907284, R013683), then book and page.',
      ('Quay','P4'):'By township, range, section.',
      ('Curry','P1'):'Parcels with the fewest documents left first, then book and page. 3 rows say CHECK FIRST: the crew probably already uploaded them under a slightly different number.',
      ('Curry','P2'):'Parcels with the fewest documents left first, then book and page.',
      ('Curry','P3'):'By township, range, section.',
}
for county in ('Quay','Curry'):
    ws.append([f'{county} ({crew[county]})']); ws.cell(row=ws.max_row,column=1).font=Font(bold=True)
    for (c,p),(lab,cnt,kind) in sorted(counts.items()):
        if c!=county: continue
        ws.append([p,lab,f'{cnt} {"documents" if kind=="docs" else "index requests"}',SORT.get((c,p),'')])
        for cc in ws[ws.max_row]: cc.alignment=Alignment(wrap_text=True,vertical='top')
ws.append([])
try: LAST=json.load(open(LASTC))
except Exception: LAST={'when':'11/30/2026 first FA-rules version','counts':{'Quay':{'P1':129,'P3':125,'P5':13},'Curry':{'P1':7,'P2':618,'P4':78}}}
ws.append([]); ws.append([f"Documents to pull: this build vs the last one ({LAST.get('when','')})"]); ws.cell(row=ws.max_row,column=1).font=Font(bold=True)
hdr(ws,['County','Priority','Last build','This build'])
for c in ('Quay','Curry'):
    lc_=LAST.get('counts',{}).get(c,{})
    for pr in sorted(set(lc_)|set(NEWC[c])):
        ws.append([c,pr,lc_.get(pr,0),NEWC[c].get(pr,0)])
ws.append([])
for line in [
 "First American's rules (Mikaela, 10/21/2026, 'changed across the board for all our partnerships'; same surface-only text as the NM scope): a released mortgage over 15 years old is not needed, nor its release or assignments; a mortgage release recorded in the last 24 months is needed. For oil and gas on a surface search: copy the first mineral severance out of the surface chain, and every oil and gas lease met in the surface chain (even released or lapsed) with its release. Not needed: lease assignments, modifications, extensions or pooling, mortgages on mineral interests, and later mineral deeds outside the surface chain.",
 f"Applied here: {len([x for x in leftoff if x['rgroup']=='Mortgage'])} mortgages, {len([x for x in leftoff if x['rgroup']=='Mortgage release'])} mortgage releases and {len([x for x in leftoff if x['rgroup']=='Assignment'])} assignments recorded before 11/30/2011 moved to the 'Left off - FA rules' tab. Every Quay book-and-page document predates 2011. The tab says why for each row. A left-off mortgage is only needed if the index shows no release for it.",
 f"Oil and gas leases, lease releases and mineral deeds signed by someone we do not see among the deed parties for the parcel ({len(agentref)} rows) are outside the scope of work and are NOT on the crew tabs. They are on the 'Agents only - O&G (crew skip)' tab for agents to check: if an agent finds that signer did own the surface, the agent requests that one document through Basecamp. Releases we could not sort between lease and mortgage stay on the list marked CHECK FIRST.",
 f"{len(foundl)} documents were found on SharePoint under other file names (dashes in instrument numbers, letter-suffix pages, filed as a different deed type, or in another parcel's folder). They are on the 'On SharePoint - other names' tab, with the path. Quay documents covered only by a whole-book scan, or with a file one page off, stay on the list marked CHECK FIRST with the path.",
 "Quay court and probate records stay on the list, marked: Colin says these are being requested through Basecamp. Check Basecamp before pulling.",
 f"Also left off, as in the first version: rows with no book or page; {st['excluded'].get('R910377 only',0)} Quay documents needed only for R910377 (wrong-section sheet; P2 asks for the real Section 18 index). Curry P2 covers pre-1986 documents only (1986 and later is on ClerkTrack and was pulled 11/24-25).",
 "These lists come from indexes and section-wide abstracts and are not examined, so some rows will be other tracts. Nothing on SharePoint was moved or changed."]:
    ws.append([line]); ws.merge_cells(start_row=ws.max_row,start_column=1,end_row=ws.max_row,end_column=4); ws.cell(row=ws.max_row,column=1).alignment=Alignment(wrap_text=True,vertical='top'); ws.row_dimensions[ws.max_row].height=75
lc=['County','Was in','Doc type','Book','Page','Dated','Recorded','Grantor','Grantee','For parcel','Agent','Also needed for','Rule','Why left off']
for title,rows,extra in (('Left off - FA rules',leftoff,'reason'),('On SharePoint - other names',foundl,'where')):
    w2=wb.create_sheet(title)
    hdr(w2,lc[:12]+(['Rule','Why left off'] if extra=='reason' else ['Files found','Where (best copy)']))
    for i,wd in enumerate([8,7,9,7,7,11,11,30,30,15,15,25,16,80]): w2.column_dimensions[openpyxl.utils.get_column_letter(i+1)].width=wd
    for x in sorted(rows,key=lambda x:(x['county']!='Quay',x['prio'],x.get('rgroup',''),bn(x['book']),bn(x['page']))):
        also=', '.join(x['others'])
        w2.append([x['county'],x['prio'],x['type'],x['book'],x['page'],x['dated'],x['rec'],x['gor'],x['gee'],x['primary'],agent(x['primary']),also]+([x['rgroup'],x['reason']] if extra=='reason' else [x['nfiles'],x['where']]))
        for c in w2[w2.max_row]: c.alignment=Alignment(wrap_text=True,vertical='top')
    w2.freeze_panes='A2'
wa=wb.create_sheet('Agents only - O&G (crew skip)')
wa.append(['AGENTS ONLY - CREWS DO NOT PULL THESE. Oil and gas leases, lease releases and mineral deeds signed by someone we do not see in the parcel\'s surface chain. They are outside the scope of work (FA only needs O&G met in the surface chain). For reference while examining: if you find the signer did own the surface of your parcel, request that document through Basecamp.'])
wa.merge_cells(start_row=1,start_column=1,end_row=1,end_column=13); wa.cell(row=1,column=1).font=Font(bold=True,size=12,color='C00000'); wa.cell(row=1,column=1).alignment=Alignment(wrap_text=True,vertical='top'); wa.row_dimensions[1].height=48
hdr(wa,['County','Was in','Doc type','Book','Page','Dated','Recorded','Grantor','Grantee','For parcel','Agent','Also needed for','Why it is here'])
for i,wd in enumerate([8,7,9,7,7,11,11,30,30,15,15,25,80]): wa.column_dimensions[openpyxl.utils.get_column_letter(i+1)].width=wd
for x in sorted(agentref,key=lambda x:(x['county']!='Quay',x['primary'],bn(x['book']),bn(x['page']))):
    wa.append([x['county'],x['prio'],x['type'],x['book'],x['page'],x['dated'],x['rec'],x['gor'],x['gee'],x['primary'],agent(x['primary']),', '.join(x['others']),x['reason']])
    for c in wa[wa.max_row]: c.alignment=Alignment(wrap_text=True,vertical='top')
wa.freeze_panes='A3'
wb.move_sheet(wa,offset=-(len(wb.sheetnames)-1-3))  # place right after the two crew tabs
# rows the crew marked that are no longer on the list (filed, or ruled out) - kept so nothing typed is lost
w3=wb.create_sheet('Crew marks - rows dropped')
hdr(w3,['County','Was in','Book / S-T-R','Page / parcel','Doc type','Pulled? (Y/N)','Crew notes','Why it is off the list'])
for i,wd in enumerate([8,7,14,14,10,9,50,60]): w3.column_dimensions[openpyxl.utils.get_column_letter(i+1)].width=wd
fl_keys={(x['county'],str(x['book']),str(x['page'])) for x in foundl}
lo_keys={(x['county'],str(x['book']),str(x['page'])) for x in leftoff}
ar_keys={(x['county'],str(x['book']),str(x['page'])) for x in agentref}
for (cty,b,pg,t),(pulled,notes,pr,apn) in sorted(marks.items()):
    why='Moved to Agents only - O&G (crew skip): outside the scope of work' if (cty,b,pg) in ar_keys else 'Filed on SharePoint since the last build' if (cty,b,pg) not in fl_keys|lo_keys else ('Found on SharePoint under another name' if (cty,b,pg) in fl_keys else 'Not needed under First American rules')
    w3.append([cty,pr,b,pg,t,pulled,notes,why])
for (cty,strr,apn),(pulled,notes,pr) in sorted(idxmarks.items()):
    w3.append([cty,pr,strr,apn,'index',pulled,notes,'Index now on file'])
# ---- save: backup previous, write temp, replace
if A.dry_run:
    tmp=os.path.join(tempfile.gettempdir(),OUTNAME); wb.save(tmp); log('DRY RUN',f'wrote {tmp}; counts {json.dumps({c:dict(v) for c,v in NEWC.items()})}'); sys.exit(0)
bdir=os.path.join(ARCH,'Crew pull list backups'); os.makedirs(bdir,exist_ok=True)
if os.path.exists(OUT):
    shutil.copy2(OUT,os.path.join(bdir,f"FAT NM - Crew pull lists by priority (before {NOW:%Y-%m-%d %H%M}).xlsx"))
    olds=sorted(glob.glob(os.path.join(bdir,'FAT NM - Crew pull lists by priority (before *).xlsx')))
    for o in olds[:-15]: os.remove(o)
tmp=os.path.join(PEND,'~build-crew-pull-lists.tmp.xlsx'); wb.save(tmp)
try:
    os.replace(tmp,OUT); where=OUT
except PermissionError:
    where=os.path.join(PEND,f"FAT NM - Crew pull lists by priority (built {NOW:%Y-%m-%d}).xlsx"); os.replace(tmp,where)
    log('LOCKED',f'current workbook was locked (open on this PC?); wrote {os.path.basename(where)} instead')
json.dump({'when':NOW.strftime('%m/%d/%Y %I:%M %p'),'counts':{c:dict(v) for c,v in NEWC.items()}},open(LASTC,'w'))
log('OK',f"{os.path.basename(where)}; to pull {json.dumps({c:dict(v) for c,v in NEWC.items()})}; left off {len(leftoff)}; agents-only O&G {len(agentref)}; found elsewhere {len(foundl)}; marks on dropped rows {len(marks)+len(idxmarks)}; tracker {'ok' if tr else 'NOT FOUND'}")
