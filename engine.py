import csv, io, re, datetime as dt, ipaddress, socket, time, urllib.robotparser
from urllib.parse import urlsplit, urljoin
import requests
from bs4 import BeautifulSoup
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill

def norm(x): return re.sub(r'[^A-Z0-9]', '', str(x or '').upper())
def rows(ws):
    headers=[str(c.value or '').strip() for c in ws[1]]
    for i,r in enumerate(ws.iter_rows(min_row=2,values_only=True),2):
        yield i,dict(zip(headers,r))
def clean_email(v):
    return str(v).strip() if v and re.fullmatch(r'[\w.+-]+@[\w.-]+\.[A-Za-z]{2,}',str(v).strip()) and '*' not in str(v) else None

def merge(excel, mca):
    w=load_workbook(io.BytesIO(excel)); s=w['Leads']; src=w['CIN Details']; cols={c.value:c.column for c in s[1] if c.value}
    def put(i,k,v,replace=False):
        if v is None or v=='': return
        if k not in cols:
            cols[k]=max(cols.values())+1; c=s.cell(1,cols[k],k); c.font=Font(bold=True,color='FFFFFF'); c.fill=PatternFill('solid',fgColor='174B68')
        c=s.cell(i,cols[k]);
        if replace or c.value in (None,''): c.value=v
    byid={}; byname={}; last=1
    for i,r in rows(s):
        if not r.get('Startup Name'): continue
        last=i; key=norm(r.get('CIN / Pvt Ltd Reg. No.')); name=norm(r['Startup Name'])
        if key: byid[key]=i
        byname.setdefault(name,[]).append(i)
    for _,r in rows(src):
        name=r.get('Company Name'); key=norm(r.get('Lead ID (CIN/LLPIN)'))
        if not name: continue
        candidates=byname.get(norm(name),[]); i=byid.get(key)
        if i is None and len(candidates)==1:
            old=norm(s.cell(candidates[0],cols['CIN / Pvt Ltd Reg. No.']).value)
            if not old or old==key: i=candidates[0]
        if i is None: last+=1; i=last; byname.setdefault(norm(name),[]).append(i)
        if key: byid[key]=i
        mapping={'Startup Name':name,'CIN / Pvt Ltd Reg. No.':r.get('Lead ID (CIN/LLPIN)'),'Industry':r.get('Business Activity (MCA)'),'Sector Group':r.get('Sector Group'),'Area':r.get('District'),'Phone Number':r.get('Mobile Number'),'Email':clean_email(r.get('Contact Email')) or clean_email(r.get('Email (partly masked, public)')),'Website':r.get('Website'),'Incorporation Date':r.get('Date of Incorporation'),'Lead Source':'CIN Details'}
        for k,v in mapping.items(): put(i,k,v)
    wanted={norm(r.get('CIN / Pvt Ltd Reg. No.')) for _,r in rows(s) if r.get('Startup Name')}; wanted.discard('')
    matches={}
    if mca:
        reader=csv.DictReader(io.TextIOWrapper(io.BytesIO(mca),encoding='utf-8-sig',errors='replace'))
        if not {'CIN','Company Registration Date'}.issubset(reader.fieldnames or []): raise ValueError('Unexpected MCA CSV headers')
        for r in reader:
            key=norm(r['CIN']);
            if key in wanted: matches[key]=r
    for i,r in rows(s):
        if not r.get('Startup Name'): continue
        m=matches.get(norm(r.get('CIN / Pvt Ltd Reg. No.')))
        put(i,'MCA Verification','CIN matched' if m else 'Not matched / not supplied',True)
        if m:
            for a,b in {'MCA Company Name':'Company Name','MCA Industry':'Company Industrial Classification','Registered Address':'Company Address','Company Status':'Company Status','Authorised Capital':'Authorized Capital','Paid-up Capital':'Paidup Capital','Incorporation Date':'Company Registration Date'}.items(): put(i,a,m.get(b),True)
        d=s.cell(i,cols['Incorporation Date']).value if 'Incorporation Date' in cols else None
        try:
            date=d.date() if isinstance(d,dt.datetime) else dt.date.fromisoformat(str(d)[:10]); put(i,'Company Age (days)',(dt.date.today()-date).days,True)
        except (ValueError,TypeError): pass
    return w,s,put,len(matches)

def discover(key,name,area):
    r=requests.post('https://places.googleapis.com/v1/places:searchText',headers={'X-Goog-Api-Key':key,'X-Goog-FieldMask':'places.id,places.displayName,places.formattedAddress,places.websiteUri'},json={'textQuery':f'{name} {area or "Tamil Nadu"} India','pageSize':3},timeout=20)
    if not r.ok: raise RuntimeError(f'Places API HTTP {r.status_code}')
    return r.json().get('places',[])

def safe(url):
    p=urlsplit(url)
    if p.scheme not in ('http','https') or not p.hostname or p.username or p.password or p.port not in (None,80,443): raise ValueError('Unsafe URL')
    for a in socket.getaddrinfo(p.hostname,None):
        if not ipaddress.ip_address(a[4][0]).is_global: raise ValueError('Non-public address')
    return url

def fetch(url):
    for _ in range(4):
        safe(url)
        with requests.get(url,headers={'User-Agent':'ESEC-IIF-LeadResearch/1.0'},timeout=12,allow_redirects=False,stream=True) as r:
            if r.is_redirect: url=urljoin(url,r.headers['Location']); continue
            r.raise_for_status(); data=bytearray()
            for chunk in r.iter_content(16384):
                data.extend(chunk)
                if len(data)>1000000: break
            return data.decode(r.encoding or 'utf-8',errors='replace'),url
    raise ValueError('Too many redirects')

def scan(url):
    if not url.startswith(('http://','https://')): url='https://'+url
    p=urlsplit(safe(url)); root=f'{p.scheme}://{p.netloc}'; robot=urllib.robotparser.RobotFileParser()
    try: raw,_=fetch(root+'/robots.txt'); robot.parse(raw.splitlines())
    except requests.HTTPError as e:
        if e.response.status_code!=404: raise
        robot.parse([])
    emails=set(); phones=set(); sources=[]; queue=[url]; visited=set()
    while queue and len(visited)<4:
        u=queue.pop(0)
        if u in visited or not robot.can_fetch('ESEC-IIF-LeadResearch',u): continue
        visited.add(u); html,final=fetch(u)
        if urlsplit(final).hostname!=p.hostname: continue
        soup=BeautifulSoup(html,'html.parser'); found=False
        for a in soup.select('a[href]'):
            h=a['href']; low=h.lower()
            if low.startswith('mailto:'):
                e=clean_email(h[7:].split('?')[0]);
                if e: emails.add(e); found=True
            elif low.startswith('tel:'):
                phone=re.sub(r'[^\d+]','',h[4:]);
                if 10<=len(phone.lstrip('+'))<=13: phones.add(phone); found=True
            elif re.search(r'contact|about',h,re.I):
                link=urljoin(final,h)
                if urlsplit(link).hostname==p.hostname and link not in queue: queue.append(link)
        for e in re.findall(r'[\w.+-]+@[\w.-]+\.[A-Za-z]{2,}',soup.get_text(' ')):
            if clean_email(e): emails.add(e); found=True
        if found: sources.append(final)
        time.sleep(.5)
    return sorted(emails),sorted(phones),sources

def export(w):
    b=io.BytesIO(); w.save(b); return b.getvalue()

def search_web(key,name,area,source='All web'):
    domains={'IndiaMART':'indiamart.com','Justdial':'justdial.com','Startup India':'startupindia.gov.in','Corporate directories':'thecompanycheck.com OR site:tofler.in'}
    q=f'"{name}" {area or "Tamil Nadu"} India contact email phone'
    if source in domains: q+=' site:'+domains[source]
    r=requests.get('https://serpapi.com/search.json',params={'engine':'google','q':q,'api_key':key,'gl':'in','hl':'en','num':5},timeout=25)
    if not r.ok: raise RuntimeError(f'Search API HTTP {r.status_code}')
    data=r.json()
    if data.get('error'): raise RuntimeError('Search provider returned an error; check key and quota')
    return [{k:x.get(k,'') for k in ('title','link','snippet')} for x in data.get('organic_results',[])[:5]]
