import json, glob, re, os, hashlib, collections
S=os.path.dirname(os.path.abspath(__file__))
P='/root/.claude/projects/-home-user-routines-ppc/788513b9-87e6-5715-9d11-6a0e5a2c7453'
seen=set(); by=collections.defaultdict(list); dec=json.JSONDecoder()
def add(rows):
    if not rows or 'search_term' not in rows[0] or 'account_name' not in rows[0]: return
    h=hashlib.md5(json.dumps(rows,sort_keys=True).encode()).hexdigest()
    if h in seen: return
    seen.add(h)
    for r in rows: by[r['account_name']].append(r)
for f in glob.glob(P+'/tool-results/*.txt'):
    try: d=json.load(open(f))
    except Exception: continue
    if isinstance(d,dict): add(d.get('data') or [])
def walk(o):
    if isinstance(o,str): yield o
    elif isinstance(o,dict):
        for v in o.values(): yield from walk(v)
    elif isinstance(o,list):
        for v in o: yield from walk(v)
for f in glob.glob('/tmp/claude-0/-home-user-routines-ppc/788513b9-87e6-5715-9d11-6a0e5a2c7453/tasks/*.output'):
    for line in open(f,errors='ignore'):
        if 'account_name' not in line: continue
        try: obj=json.loads(line)
        except Exception: continue
        for s in walk(obj):
            for m in re.finditer(r'\{"status":\s*"done",\s*"data":', s):
                try: d,_=dec.raw_decode(s[m.start():])
                except Exception: continue
                add(d.get('data') or [])
KEY={'**ASRV':'ASRV','Griffin Funding':'Griffin','LEARN':'LEARN','Spotlight.Vegas':'Spotlight','EcoPeaCo Canada Google Ads':'EcoPeaCo CA','EcoPeaCo USA Google Ads':'EcoPeaCo US','GoGather':'GoGather','Ripco Products':'Ripco','We Buy Exotics':'We Buy'}
raw={KEY[a]:rows for a,rows in by.items()}
for k in ['Sunrise','TriActive','Eurolog']:
    raw[k]=json.load(open(f'{S}/data/{k}.json'))
out={}
for k,rows in raw.items():
    agg={}
    for r in rows:
        st=r.get('search_term')
        if not st: continue
        a=agg.setdefault(st,{'search_term':st,'impressions':0,'clicks':0,'spend':0.0,'conversions':0.0,'conversion_value':0.0,'campaigns':set()})
        for f in ['impressions','clicks','spend','conversions','conversion_value']: a[f]+=r.get(f) or 0
        if r.get('campaign'): a['campaigns'].add(r['campaign'])
    L=[a for a in agg.values() if a['clicks']>=1 or a['spend']>=1.0]
    for a in L: a['campaigns']=', '.join(sorted(a['campaigns']))
    L.sort(key=lambda a:-a['spend'])
    out[k]=L
    print(k,'rawrows',len(rows),'terms',len(L),'spend',round(sum(a['spend'] for a in L),2),'conv',round(sum(a['conversions'] for a in L),1))
json.dump(out,open(f'{S}/agg.json','w'))
