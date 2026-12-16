"""Read the three FS exports and retain matrix row references for every lookup."""
import re
from collections import defaultdict
from pathlib import Path
import pandas as pd
from openpyxl import load_workbook

def txt(v):
    return '' if v is None else str(v).strip()
def norm(v):
    return ' '.join(txt(v).upper().split())
def city(v):
    t=re.sub('[^A-Z0-9]','',norm(v))
    return {'BANGALORE':'BENGALURU','BANGLORE':'BENGALURU','AHMADABAD':'AHMEDABAD','MADRAS':'CHENNAI','GURGAON':'GURUGRAM','MYSORE':'MYSURU','TRIVANDRUM':'THIRUVANANTHAPURAM','COCHIN':'KOCHI','VIZAG':'VISAKHAPATNAM','VISHAKAPATNAM':'VISAKHAPATNAM'}.get(t,t)
def mails(*parts):
    return '; '.join(dict.fromkeys(s.lower() for part in parts for s in re.findall(r'[\w.%+-]+@[\w.-]+\.[A-Za-z]{2,}',txt(part))))
def rows(path,sheet):
    return pd.read_excel(path,sheet_name=sheet,dtype=str,keep_default_na=False)

# Column positions in the source sheets, one-based: PUDO, city, vendor code, first name for each level.
LAYOUT={'TVSE':(3,5,4,[8,11,14,17,20]),'CONSERVE':(3,5,4,[8,11,14,17,20]),'Wipro':(2,4,1,[6,9,12,15]),'SYSNET':(1,3,0,[4,7,10,13]),'TATA':(2,1,0,[3,6,9,12,15]),'JETKING':(3,6,5,[7,10,13,16])}
TABS={'TVS ELECTRONICS LTD':'TVSE','TATA ELXSI LTD':'TATA','WIPRO':'Wipro','RELIANCE':'ResQ'}
class Routing:
    def __init__(self,inbox,pin,matrix):
        self.inbox=rows(inbox,0) if inbox else pd.DataFrame(columns=['Ticket Number','Work Order','Machine Serial No','Sub Vendor ID','Sub Vendor City','Ticket Status','LOB'])
        self.pending=self.inbox[self.inbox['Ticket Status'].map(norm)=='NEED FOR CLARIFICATION'].copy()
        if self.pending['Ticket Number'].duplicated().any(): raise ValueError('Duplicate NFU ticket numbers in inbox')
        self.ons=rows(pin,'New PUDO CCI Details')
        self.ons=self.ons[self.ons['ONS STATUS'].map(norm)=='ACTIVE']
        self.pins=rows(pin,'Pincode Mapping')
        self.pin_cities=self.pins['City'].map(city);self.pin_areas=self.pins['Area'].map(city)
        self.wb=load_workbook(matrix,data_only=True)
        for frame,required in [(self.inbox,['Ticket Number','Work Order','Machine Serial No','Sub Vendor ID','LOB','Sub Vendor City']), (self.ons,['ONS vendor  code','PUDO ID','FS Partner','LOCATION','Region']), (self.pins,['Postcode','ONS STANDARD','ONS PCPS'])]:
            missing=set(required)-set(frame.columns)
            if missing:raise ValueError('Missing source fields: '+', '.join(sorted(missing)))
        if not {norm(k) for k in LAYOUT}.intersection(map(norm,self.wb.sheetnames)):raise ValueError('No recognized onsite matrix worksheets')
        self.matrix=defaultdict(list)
        self.special=[]
        self.summary = {}
        process = ''
        for row in self.wb['SUMMARY'].values:
            if txt(row[1]): process=norm(row[1])
            if norm(row[2])!='ONSITE/PARTNER ENGAGEMENT':continue
            tab={'RELIANCE':'ResQ','WIPRO':'Wipro','TATA ELXSI':'TATA'}.get(process,process)
            manager=txt(row[7])
            self.summary[tab]={'Onsite analyst':txt(row[3]),'Analyst email':mails(row[4]),
                               'Vendor manager':manager,'Vendor manager email':''}
        for sh in self.wb:
            for area in list(sh.merged_cells.ranges):
                value=sh.cell(area.min_row,area.min_col).value
                sh.unmerge_cells(str(area))
                for rr in sh[str(area)]:
                    for c in rr:c.value=value
            tab=next((k for k in LAYOUT if norm(k)==norm(sh.title)),None)
            if tab is None:continue
            pc,cc,vc,levels=LAYOUT[tab]
            # December layout differs from older Wipro/TATA sheets.
            if tab=='Wipro' and norm(sh.cell(1,7).value)=='SLC NAME': levels=[7,10,13,16]
            if tab=='TATA' and norm(sh.cell(1,1).value)=='PUDO ID': pc,cc,vc,levels=1,3,0,[4,7,10,13,16]
            for i,r in enumerate(sh.values,1):
                if sh.title=='TVSE' and any('BELOW CCI' in norm(v) for v in r):break
                code=norm(r[pc-1])
                if not re.fullmatch(r'(?:TVS|CSP|WPS?|SGT|TAT|JT)\d+',code): continue
                obj={'ref':f'{sh.title} row {i}','code':code,'city':txt(r[cc-1]),'vendor':txt(r[vc-1]) if vc else ''}
                for n,k in enumerate(levels,1):
                    obj[f'L{n} name']=txt(r[k-1]);obj[f'L{n} email']=mails(r[k if tab=='Wipro' else k+1])
                self.matrix[tab].append(obj)
        # Use PIN service territories only as corroboration when a ticket lacks a service PIN.
        self.tata_territories=set()
        for service in ('ONS STANDARD','ONS PCPS'):
            for pid, place in self.pins[[service,'City']].drop_duplicates().itertuples(index=False,name=None):
                if norm(pid).startswith('TAT'):
                    self.tata_territories.add((service,norm(pid),city(place)))
        def register(tab,row,role,scope,namecol,mailcol):
            sheet=self.wb[next(n for n in self.wb.sheetnames if norm(n)==norm(tab))]; self.special.append({'Partner':tab,'Scope':scope,'Role':role,'Name':txt(sheet.cell(row,namecol).value),'Email':mails(sheet.cell(row,mailcol).value),'Source':f'{tab} row {row}'})
        # Section titles are located before registering their relative rows.
        for tab in ('SYSNET','JETKING','CONSERVE','TATA','ResQ'):
            actual=next((n for n in self.wb.sheetnames if norm(n)==norm(tab)),None)
            if actual is None:continue
            for i,r in enumerate(self.wb[actual].values,1):
                if tab=='SYSNET' and norm(r[0])=='NAME' and norm(r[3])=='LOCATION':
                    for j in range(i+1,self.wb[next(n for n in self.wb.sheetnames if norm(n)==norm(tab))].max_row+1):
                        zone=txt(self.wb[next(n for n in self.wb.sheetnames if norm(n)==norm(tab))].cell(j,4).value)
                        if not zone or not mails(self.wb[next(n for n in self.wb.sheetnames if norm(n)==norm(tab))].cell(j,3).value):break
                        register(tab,j,'Zone contact',zone,1,3)
                if tab=='TATA' and norm(r[0])=='PAN INDIA':
                    if norm(r[1]).startswith(('COMPLI','COMPLAI')):register(tab,i,'Compliance L1','PAN India',3,5)
                    elif norm(r[1])=='RMA':register(tab,i,'RMA L1','PAN India',3,5)
                if tab=='SYSNET' and norm(r[0])=='HEAD OF OPERATIONS':
                    register(tab,i+2,'Head of Operations','Partner management',3,4)
                if tab=='JETKING' and 'TECH LEAD' in norm(r[1]):register(tab,i,'Tech Lead','Technical / WRP / FSE adherence',1,4)
                if tab=='CONSERVE' and 'TECHNICAL GOVERNANCE/' in norm(r[0]):
                    for j in range(i+3,i+7):register(tab,j,'Technical L1',txt(self.wb[next(n for n in self.wb.sheetnames if norm(n)==norm(tab))].cell(j,1).value)+' | CID / WRP',2,4)
                if tab=='CONSERVE' and norm(r[0])=='ESCALATION MATRIX':
                    for j in range(i+3,i+7):
                        for lv,k in [(1,2),(2,5),(4,8)]: register(tab,j,f'Regional L{lv}',txt(self.wb[next(n for n in self.wb.sheetnames if norm(n)==norm(tab))].cell(j,1).value),k,k+2)
                if tab=='TATA' and norm(r[0])=='PAN INDIA' and 'COMPL' in norm(r[1]):
                    register(tab,i,'Program Manager','Partner management',9,11)
                if tab=='ResQ' and norm(r[1]).endswith(' REGION'):
                    for j in range(2,6):
                        self.special.append({'Partner':tab,'Scope':txt(r[1]).split()[0],'Role':f'Regional L{j-1}','Name':txt(self.wb[next(n for n in self.wb.sheetnames if norm(n)==norm(tab))].cell(i+2,j).value),'Email':mails(self.wb[next(n for n in self.wb.sheetnames if norm(n)==norm(tab))].cell(i+3,j).value),'Source':f'ResQ rows {i+2}–{i+3}'})
    def route(self,t,pin=''):
        g=t.get
        out={'NFU Ticket #':g('Ticket Number'),'WO #':g('Work Order'),'Serial Number':g('Machine Serial No'),'LOB':g('LOB'),'NFU city':g('Sub Vendor City'),'Vendor ID':g('Sub Vendor ID')}
        def stop(reason):return dict(out,Status='Review',Reason=reason)
        vendor=txt(g('Sub Vendor ID'))[2:]
        by_code=self.ons[self.ons['ONS vendor  code']==vendor] if vendor else self.ons.iloc[:0]
        c=by_code
        if pin:
            if not re.fullmatch(r'\d{6}',pin):return stop('Enter a six-digit service PIN')
            lob=norm(g('LOB'))
            if lob in ('PREMIER SUPPORT','PREMIUM CARE'): fld='ONS PCPS'
            elif lob in ('STANDARD CONSUMER','STANDARD COMMERCIAL'): fld='ONS STANDARD'
            else:return stop('Confirm onsite service class for this LOB')
            codes={norm(v) for v in self.pins.loc[self.pins.Postcode==pin,fld] if txt(v)}
            if len(codes)!=1:return stop('PIN has no unique onsite assignment')
            c=self.ons[self.ons['PUDO ID'].map(norm).isin(codes)]
            if len(by_code) and not set(by_code['PUDO ID']).intersection(c['PUDO ID']):return stop('PIN and active ticket vendor resolve to different PUDOs')
        if len(c)!=1:return stop('No unique active onsite vendor. Check service PIN.')
        y=c.iloc[0]; code=norm(y['PUDO ID']); partner=TABS.get(norm(y['FS Partner']),norm(y['FS Partner'])); region=norm(y['Region']); where=city(y['LOCATION'])
        out.update({'PUDO':code,'Partner':partner,'PUDO city':y['LOCATION'],'Region':region})
        out.update(self.summary.get(partner,{}))
        specials=[s for s in self.special if s['Partner']==partner]
        for contact in specials:
            if contact['Scope']=='Partner management':
                out.update({'Management name':contact['Name'],'Management email':contact['Email'],'Management source':contact['Source']})
        if partner=='ResQ':
            rs=[s for s in specials if norm(s['Scope'])==region]
            for s in rs:
                lv=s['Role'].split()[-1];out[lv+' name']=s['Name'];out[lv+' email']=s['Email'];out['Matrix source']=s['Source']
        else:
            pool=self.matrix.get(partner,[])
            # Match the active partner and city first. PUDO/BP identifiers
            # only disambiguate rows within that city. Never source mail from PIN.
            city_rows=[r for r in pool if city(r['city'])==where or
                       (r['code']==code and city(r['city']).startswith(where) and where) ]
            out['City review candidates']='; '.join(r['ref']+' ('+r['code']+')' for r in city_rows)
            exact=[r for r in city_rows if r['code']==code]
            bp=[r for r in city_rows if r['vendor'] and r['vendor']==txt(y['ONS vendor  code'])]
            if exact and bp and not any(r in bp for r in exact):return stop('Matrix PUDO and BP disagree within the city; review required')
            ms=[r for r in exact if r in bp] if exact and bp else exact or bp or city_rows
            if not ms:return stop('No escalation matrix row for this partner and city; review required')
            contact_keys=[f'L{n} {kind}' for n in range(1,6) for kind in ('name','email')]
            if len(ms)>1 and len({tuple(norm(r.get(k)) for k in contact_keys) for r in ms})!=1:
                return stop('Multiple escalation matrix rows with different contacts for this city; review required')
            r=ms[0]
            out['Matrix source']='; '.join(x['ref'] for x in ms)
            out['Matrix city']=r['city']
            out['Matrix PUDO']=r['code']
            out['Location verification']='Exact PUDO/city match' if r['code']==code else 'Partner + city match (matrix PUDO differs from active PUDO)'
            out.update({k:v for k,v in r.items() if k.startswith('L')})
            if partner=='SYSNET':
                zone_contacts=[s for s in specials if s['Role']=='Zone contact' and region in re.findall(r'[A-Z]+',norm(s['Scope']))]
                if len(zone_contacts)>1:
                    zone_contacts=[s for s in zone_contacts if mails(s['Email'])==mails(out.get('L3 email'))]
                if len(zone_contacts)==1:
                    out['Zone contact']=zone_contacts[0]['Name'];out['Zone email']=zone_contacts[0]['Email'];out['Zone source']=zone_contacts[0]['Source']
            if partner=='TATA':
                out['Technical first']=out['L2 name'];out['Technical email']=out['L2 email']
                for role in ('Compliance L1','RMA L1'):
                    contacts=[s for s in specials if s['Role']==role]
                    if len(contacts)==1:
                        out[role+' name']=contacts[0]['Name'];out[role+' email']=contacts[0]['Email']

            if partner=='JETKING':
                for s in specials:
                    if s['Role']=='Tech Lead':out['Technical first']=s['Name'];out['Technical email']=s['Email']
        if partner=='CONSERVE':
            rc=[s for s in specials if s['Role']=='Technical L1' and norm(s['Scope'].split('|')[0])==region]
            if len(rc)!=1 or not rc[0]['Email']:return stop('Confirm the CONSERVE regional technical RC')
            out.update({'Technical first':rc[0]['Name'],'Technical email':rc[0]['Email'],'Technical source':rc[0]['Source']})
        if not out.get('L2 name') or not out.get('L2 email'):return stop('Missing complete Level 2 name or email')
        out['First mail To']=mails(out.get('L1 email'),out.get('Technical email'),out.get('L2 email'))
        return dict(out,Status='Draft available',Reason='')

"""Staged FS clarification dashboard. Run on the portal host behind internal HTTPS."""
from contextlib import closing
from datetime import datetime,timezone

import hashlib,hmac,html,os,secrets,sqlite3,sys,threading,time
from pathlib import Path
from fastapi import Depends, FastAPI, HTTPException, Form
from fastapi.responses import HTMLResponse,RedirectResponse
from fastapi.security import HTTPBasic
import argparse, io, json, zipfile
from fastapi import Request
from fastapi.responses import Response
from urllib.parse import urlsplit
from urllib.parse import quote,urlencode

USERS=set('dpanday agaur rkumar45 vhampiholli ms19 cyadav pkulkarni2 ar9 jahmed1 tkuppusamy asyed3 bchabuksawar ptippanna kravindra1 nr3 ss38 achoubey2 msheikh abasha1 pkumar33 svenkatraman mhussain3'.split())
MAILBOX='-BLR_CEC_FS_Team@lenovo.com'
ROOT=Path(os.getenv('FS_PORTAL_ROOT',Path(__file__).resolve().parent))
DATA=ROOT/'portal_data'/'nfu_field'; DOWNLOADS=Path(os.getenv('FS_DOWNLOADS',Path.home()/'Downloads'))
def db():
    DATA.mkdir(parents=True,exist_ok=True); c=sqlite3.connect(DATA/'field.sqlite',timeout=20)
    c.execute('CREATE TABLE IF NOT EXISTS users (login TEXT PRIMARY KEY,salt BLOB,hash BLOB)')
    c.execute('CREATE TABLE IF NOT EXISTS history (ticket TEXT,level INTEGER,login TEXT,sent TEXT,ref TEXT,PRIMARY KEY(ticket,level), UNIQUE(ref))')
    c.execute('CREATE TABLE IF NOT EXISTS holds (ticket TEXT PRIMARY KEY,login TEXT,level INTEGER,nonce TEXT,stamp TEXT)')
    c.execute('CREATE TABLE IF NOT EXISTS contacts (key TEXT PRIMARY KEY, email TEXT NOT NULL)')
    c.execute("CREATE TABLE IF NOT EXISTS sessions (token TEXT PRIMARY KEY, login TEXT NOT NULL, expires INTEGER NOT NULL)")
    c.execute('CREATE TABLE IF NOT EXISTS manual_cases (ticket TEXT PRIMARY KEY, data TEXT NOT NULL)')
    return c
def digest(p,s):return hashlib.pbkdf2_hmac('sha256',p.encode(),s,600000)
ADMIN='mkr'
def import_accounts(path):
    records=pd.read_excel(path,sheet_name='Logins',dtype=str,keep_default_na=False)
    logins=records['Username'].str.strip().str.lower()
    if set(logins)!=USERS|{ADMIN} or len(records)!=23:
        raise ValueError('Use the supplied 23-account private login workbook.')
    if records.Password.duplicated().any() or (records.Password.str.len()<8).any():
        raise ValueError('Each login requires a distinct password of at least eight characters.')
    with closing(db()) as c,c:
        c.execute('BEGIN IMMEDIATE')
        for name,pwd in zip(logins,records.Password):
            if c.execute('SELECT 1 FROM users WHERE login=?',(name,)).fetchone():continue
            salt=secrets.token_bytes(24)
            c.execute('INSERT INTO users VALUES(?,?,?)',(name,salt,digest(pwd,salt)))
auth=HTTPBasic(auto_error=False); app=FastAPI(docs_url=None,redoc_url=None,openapi_url=None)
COOKIE='fs_nfu_session'
def verified(name,password):
    name=name.strip().lower()
    with closing(db()) as conn:
        row=conn.execute('SELECT salt,hash FROM users WHERE login=?',(name,)).fetchone()
    return name if row and name in USERS|{ADMIN} and hmac.compare_digest(digest(password,row[0]),row[1]) else None
def cookie_key(request):
    return hashlib.sha256(request.cookies.get(COOKIE,'').encode()).hexdigest()
def agent(request:Request):
    with closing(db()) as conn:
        row=conn.execute('SELECT login FROM sessions WHERE token=? AND expires>?',(cookie_key(request),time.time())).fetchone()
    if not row:raise HTTPException(303,headers={'Location':'/login'})
    request.state.login=row[0]
    return row[0]
def connector_agent(request:Request,creds=Depends(auth)):
    if creds:
        name=verified(creds.username,creds.password)
        if name:return name
        raise HTTPException(401,'Invalid connector login')
    return agent(request)
def login_page(message=''):
    return shell('FS dashboard sign in','<p>'+esc(message)+'</p><form method="post" action="/login"><p><label>Username<br><input required autofocus name="username" autocomplete="username"></label></p><p><label>Password<br><input required name="password" type="password" autocomplete="current-password"></label></p><button>Sign in</button></form>')
@app.get('/login')
def login_form():return login_page()
@app.post('/login')
def login(request:Request,username:str=Form(),password:str=Form()):
    name=verified(username,password)
    if not name:
        resp=login_page('Check your username and password.');resp.status_code=401;return resp
    token=secrets.token_urlsafe(32)
    with closing(db()) as conn,conn:
        conn.execute('DELETE FROM sessions WHERE token=? OR expires<=?',(cookie_key(request),time.time()))
        conn.execute('INSERT INTO sessions VALUES(?,?,?)',(hashlib.sha256(token.encode()).hexdigest(),name,int(time.time())+43200))
    resp=RedirectResponse('/',303)
    resp.set_cookie(COOKIE,token,max_age=43200,httponly=True,samesite='lax',secure=request.url.scheme=='https')
    return resp
@app.post('/logout')
@app.post('/switch-account')
def logout(request:Request):
    with closing(db()) as conn,conn:conn.execute('DELETE FROM sessions WHERE token=?',(cookie_key(request),))
    resp=RedirectResponse('/login',303);resp.delete_cookie(COOKIE);return resp
def account_bar(user):
    return sidebar(user)
lock=threading.Lock(); current=None; seen=None; freshness='Loading field-pending data…'
import base64
BUNDLED_MATRIX_NAME = 'ASP Escalation Matrix – DEC-2026.xlsx'
BUNDLED_MATRIX = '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'

def bundled_matrix():
    folder=DATA/'bundled';folder.mkdir(parents=True,exist_ok=True)
    dest=folder/BUNDLED_MATRIX_NAME
    payload=base64.b64decode(BUNDLED_MATRIX)
    if not dest.exists() or dest.read_bytes()!=payload:
        tmp=dest.with_suffix('.tmp');tmp.write_bytes(payload);tmp.replace(dest)
    return dest

def source_name(p):
    return re.sub(r'^[0-9a-f]{64}_','',p.name)

def cached_sources():
    try:
        values=json.loads((DATA/'latest-field-only.json').read_text())
        return [Path(v) if v and Path(v).is_file() else None for v in values]
    except (OSError,ValueError,TypeError):return [None,None,None]

def matrix_rank(p):
    name=source_name(p).upper()
    m=re.search(r'(JAN|FEB|MAR|APR|MAY|JUN|JUL|AUG|SEP|OCT|NOV|DEC)[A-Z]*[\s_-]*(20\d{2})',name)
    period=int(m[2])*12+('JAN FEB MAR APR MAY JUN JUL AUG SEP OCT NOV DEC'.split().index(m[1])+1) if m else 0
    # Downloads win over embedded/cached copies within the same named month.
    return (period, int(p.parent==DOWNLOADS), p.stat().st_mtime_ns, p.name)

def files():
    # Resolve produces identically named inbox exports for several queue filters.
    # Select one complete field-only export, using its export timestamp.
    accepted=[]
    for p in DOWNLOADS.glob('NFU-Inbox*.xlsx'):
        if not p.is_file() or p.name.startswith(('~$', '.')):continue
        m=re.search(r'export_(\d{13})',p.name,re.I)
        if not m:continue
        if int(m[1])<1797075063052:continue
        stamp=(p.stat().st_size,p.stat().st_mtime_ns)
        if export_checks.get(p,(None,))[0]!=stamp:
            try:
                statuses=pd.read_excel(p,usecols=['Ticket Status'],dtype=str,keep_default_na=False)['Ticket Status']
            except (OSError,ValueError,zipfile.BadZipFile):continue
            export_checks[p]=(stamp,statuses.map(norm).eq('NEED FOR CLARIFICATION').all())
        if export_checks[p][1]:accepted.append((int(m[1]),stamp[1],p))
    newest=max(accepted,default=(0,0,None))[2]
    cached=cached_sources()
    # Use the newest eligible field-only export; retain validated sources when Downloads is cleaned.
    if cached[0]:
        m=re.search(r'export_(\d{13})',source_name(cached[0]),re.I)
        if newest is None or (m and int(m[1])>int(re.search(r'export_(\d{13})',newest.name,re.I)[1])):newest=cached[0]
    pins=[p for p in DOWNLOADS.glob('*Pincode*Mapping*Master*.xlsx') if p.is_file() and not p.name.startswith(('~$', '.'))]
    pin=max(pins,key=lambda p:p.stat().st_mtime_ns,default=cached[1])
    matrices=[p for p in DOWNLOADS.glob('ASP*Escalation*Matrix*.xlsx') if p.is_file() and not p.name.startswith(('~$', '.'))]
    matrices += [bundled_matrix()]
    if cached[2]:matrices.append(cached[2])
    matrix=max(matrices,key=matrix_rank)
    return [newest,pin,matrix]
export_checks={}
def update():
    global current,seen,freshness
    with lock:
        try:
            paths=files()
            if paths[0] is None:raise ValueError('Place the field-pending NFU export in Downloads.')
            if not all(paths[1:]):raise ValueError('Place the PIN master in Downloads; the December escalation matrix is built in.')
            key=[(str(p),p.stat().st_size,p.stat().st_mtime_ns) if p else None for p in paths]
            if key==seen:freshness='';return
            trial=Routing(*paths)
            trial.inbox_name=source_name(paths[0]) if paths[0] else 'No inbox loaded'
            trial.master_names=[source_name(p) for p in paths[1:]]
            checked=[(str(p),p.stat().st_size,p.stat().st_mtime_ns) if p else None for p in paths]
            if checked!=key:raise ValueError('Import still being written')
            # Store immutable input versions; publish one manifest after all three validate.
            import json
            DATA.mkdir(parents=True,exist_ok=True);snap=DATA/'sources';snap.mkdir(exist_ok=True);saved=[]
            for p in paths:
                if p is None:saved.append(None);continue
                payload=p.read_bytes();dest=snap/(hashlib.sha256(payload).hexdigest()+'_'+source_name(p))
                if not dest.exists():
                    tmp=dest.with_suffix('.tmp');tmp.write_bytes(payload);tmp.replace(dest)
                saved.append(str(dest))
            if key!=[(str(p),p.stat().st_size,p.stat().st_mtime_ns) if p else None for p in paths]:raise ValueError('Source changed during import')
            tmp=DATA/'latest.tmp';tmp.write_text(json.dumps(saved));tmp.replace(DATA/'latest-field-only.json')
            current,seen,freshness=trial,key,''
        except Exception as e:
            freshness=f'Check Downloads before mailing: {e}'
            if current is None and (DATA/'latest-field-only.json').is_file():
                import json
                try:
                    saved_paths=json.loads((DATA/'latest-field-only.json').read_text());cached=Routing(*saved_paths)
                    cached.inbox_name=Path(saved_paths[0]).name.split('_',1)[-1] if saved_paths[0] else 'No inbox loaded'
                    cached.master_names=[source_name(Path(p)) for p in saved_paths[1:]]
                    current=cached
                except Exception as cache_error:
                    freshness+=' | Saved snapshot could not be loaded: '+str(cache_error)
@app.on_event('startup')
def start():
    def watch():
        while True:
            try:
                update()
            except Exception:
                import logging
                logging.exception('Field-pending import failed')
            time.sleep(60)
    threading.Thread(target=watch,daemon=True).start()
def esc(s):return html.escape(str(s),quote=True)
def shell(title,body):
    return HTMLResponse('<meta charset=utf-8><meta name=viewport content="width=device-width,initial-scale=1"><title>'+esc(title)+'</title><style>*{box-sizing:border-box}body{font:16px/1.48 Aptos,Segoe UI,Arial,sans-serif;color:#19283c;max-width:1110px;margin:0 auto;padding:32px 24px 64px;background:#f6f8fb}h1{font-size:32px;letter-spacing:-.025em;margin:0;padding:18px 0 12px;border-top:5px solid #b51e32}h2{font-size:22px}table{width:100%;border-collapse:collapse;background:white}td,th{padding:9px 12px;text-align:left;border-bottom:1px solid #dfe5eb;overflow-wrap:anywhere}th{background:#193651;color:white}tr:nth-child(even) td{background:#f2f6fa}a{color:#005680}button{background:#155879;color:white;border:0;border-radius:4px;font-weight:600;cursor:pointer}button,input,textarea{font:inherit;padding:8px}input,textarea{border:1px solid #a8b5c2;border-radius:4px}form{margin:10px 0}p{margin:10px 0}textarea{width:100%}pre{white-space:pre-wrap} .account{display:flex;align-items:center;gap:10px;justify-content:flex-end}.account form{margin:0}.account b{margin-right:auto}.account button{background:#193651}textarea{resize:vertical}body:has(aside){max-width:1400px;margin-left:228px;padding:34px clamp(20px,4vw,65px);background:#f5f7fa}aside{position:fixed;inset:0 auto 0 0;width:228px;background:#132c44;color:white;padding:30px 22px;display:flex;flex-direction:column;gap:11px;z-index:1}aside .brand{font-size:23px;font-weight:750;background:#cb202e;color:white;padding:1px 9px;align-self:flex-start}aside hr{width:100%;border:0;border-top:1px solid #657989}aside a{display:block;padding:9px;color:#fff;text-decoration:none;border-radius:4px}aside a:hover,aside a:focus{background:#304c65}aside footer{margin-top:auto}aside footer form{display:inline-block;margin-right:4px}aside footer button{background:white;color:#193651;font-size:13px}.card{background:white;border:1px solid #cfdae2;border-radius:8px;padding:22px 26px;margin:18px 0}.card h2{margin-top:0}.grid{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:18px;margin-bottom:20px}label{font-weight:600}.grid input{display:block;width:100%;margin-top:5px;font-weight:400}.notice{background:#fff0cd;padding:14px}.button{display:inline-block;padding:8px 14px;background:#155879;color:white;border-radius:4px}select{max-width:100%;padding:9px}.card p{margin:1em 0}@media(max-width:720px){body:has(aside){margin:0;padding:14px}aside{position:static;width:100%;display:block}aside a,aside footer form{display:inline-block}aside footer{margin-top:7px}.grid{grid-template-columns:1fr}}</style><h1>'+esc(title)+'</h1>'+body)
def lookup(ticket,pin=''):
    src=current
    if not src:raise HTTPException(503,'Waiting for the three Downloads files')
    items=src.pending[src.pending['Ticket Number'].map(norm)==norm(ticket)]
    if len(items)!=1:raise HTTPException(404,'Not in current clarification queue')
    record=items.iloc[0].to_dict()
    with closing(db()) as c:saved=c.execute('SELECT data FROM manual_cases WHERE ticket=?',(ticket,)).fetchone()
    if saved:
        old=json.loads(saved[0])
        if old.get('Selected PUDO') and not pin:
            try:return resolve_entry(ticket,record['Work Order'],record['Machine Serial No'],old['Service location'],old.get('Selected PUDO',''))[2]
            except ValueError as e:raise HTTPException(409,str(e))
    return src.route(record,pin)
def refs(c,ticket):
    return c.execute('SELECT level,login,sent,ref FROM history WHERE ticket=? ORDER BY level',(ticket,)).fetchall()
STAGES=['Initial email','1st reminder','2nd reminder','3rd reminder','4th reminder']
def refs_for_ticket(ticket):
    with closing(db()) as c:return refs(c,ticket)
def settings():
    with closing(db()) as c:return dict(c.execute('SELECT key,email FROM contacts'))
def prepare(row,level):
    conf=settings()
    if not 1<=level<=5:raise ValueError('All four reminders are recorded.')
    partner=row.get('Partner','')
    l2=row.get('L2 email','')
    if row['Status']!='Draft available':
        raise ValueError(row['Reason'])
    to=mails(row.get('L1 email'),row.get('Technical email'),l2)
    if not to:raise ValueError('No verified escalation matrix email address.')
    cc=MAILBOX
    names=[row.get('Technical first'),row.get('L2 name')]
    intro='The field engineer raised the NFU ticket with insufficient details. We requested additional clarification through Resolve, but the required information has not yet been received.'
    if level>=2:
        if not row.get('L3 email') or not row.get('L4 email'):raise ValueError('Confirm the onsite Level 3 and Level 4 contacts.')
        to=mails(to,row['L3 email'],row['L4 email'],row.get('Zone email'));names=[row.get('L3 name'),row.get('L4 name')]
        intro='We are following up on the clarification requested through Resolve. The field engineer raised the NFU ticket with insufficient details, and the requested information is still pending despite our earlier communication.'
    if level>=3:
        analyst=row.get('Analyst email')
        if not analyst:raise ValueError('Onsite SUMMARY analyst email is missing.')
        cc=mails(cc,analyst)
        management=row.get('Management email') or conf.get('management:'+partner)
        if not management:raise ValueError('Confirm partner management for '+partner+' in Admin contacts.')
        to=mails(to,management)
        names=[row.get('Management name') or partner+' management']
        if partner=='TATA':
            for role in ('Compliance L1','RMA L1'):
                if not row.get(role+' email'):raise ValueError('Confirm TATA PAN India '+role+' contact')
                to=mails(to,row[role+' email']);names.append(row[role+' name'])
    if level>=4:
        jayaram=conf.get('jayaram') or 'jr4@lenovo.com'
        if not jayaram:raise ValueError('Enter Jayaram’s verified email in Admin contacts.')
        to=mails(to,jayaram,'kshashi@lenovo.com');names=['Jayaram','Shashikumar DY']
    if level==5:
        vm=row.get('Vendor manager');vm_email=row.get('Vendor manager email') or conf.get('manager:'+norm(vm))
        if not vm or not vm_email:raise ValueError('Confirm the email for the onsite vendor manager: '+(vm or partner))
        to=mails(to,vm_email);names=[vm]
    # An analyst stays in Cc unless explicitly escalated into To (e.g. Shashi).
    cc='; '.join(dict.fromkeys(address for address in (cc+'; Manikanta KR; kramadass@lenovo.com; Satish Kumar18').split('; ') if address.lower() not in to.lower().split('; ')))
    names=', '.join(dict.fromkeys(txt(x).title() if txt(x).isupper() else txt(x) for x in names if txt(x)))
    # Greet the actual verified escalation contact; fall back to the active PUDO email.
    greeting=names or to.split('; ')[0]
    action='Your urgent support is required to coordinate with the field engineer and ensure the requested details are updated in the Resolve ticket. Kindly confirm by reply once updated.'
    if level>=3:
        action='Your urgent intervention is required to coordinate with the field team and ensure the requested clarification is updated in Resolve without further delay. Kindly confirm by reply once updated.'
    body='Hi '+greeting+',\n\n'+intro+'\n\n'+'NFU Ticket # '+row['NFU Ticket #']+' | WO # '+row['WO #']+' | Serial Number '+row['Serial Number']+'\n\n'+action
    subject=' || '.join([row['NFU Ticket #'],row['WO #'],row['Serial Number'],'Clarification required'])
    warning='Recipient source: ASP escalation matrix | '+row.get('Matrix source','')+' | '+row.get('Matrix city',row.get('PUDO city',''))
    if row.get('Location verification'):warning+=' | '+row['Location verification']
    return dict(subject=subject,to=to,cc=cc,body=body,level=level,warning=warning)
def sidebar(user):
    items=[('/','New escalation'),('/search','Ticket search'),('/setup','Outlook setup')]
    if user==ADMIN:items.append(('/admin','Admin settings'))
    return ('<aside><div class="brand">Lenovo</div><b>India Field Support</b><hr>'+
            ''.join('<a href="'+path+'">'+label+'</a>' for path,label in items)+
            '<footer><small>Release 12 Dec 2026 · 18:42</small><br><b>'+esc(user)+'</b> · '+('Admin' if user==ADMIN else 'FS user')+
            '<form method="post" action="/switch-account"><button>Switch account</button></form><form method="post" action="/logout"><button>Sign out</button></form></footer></aside>')

def snapshot_rows():
    if current is None:return pd.DataFrame(columns=['Ticket Number','Work Order','Machine Serial No','Sub Vendor City','Ticket Status','Source'])
    return current.pending.assign(Source=current.inbox_name)

def candidates(src,record,location):
    active=src.ons
    vendor=txt(record.get('Sub Vendor ID'))[2:]
    by_vendor=active[active['ONS vendor  code']==vendor] if vendor else active.iloc[:0]
    if not location:return by_vendor
    is_pin=location.isdigit()
    if is_pin and len(location)!=6:raise ValueError('Enter the six-digit service PIN.')
    key=city(location)
    loc=src.pins[src.pins.Postcode.eq(location)] if is_pin else src.pins[src.pin_cities.eq(key)|src.pin_areas.eq(key)]
    lob=norm(record.get('LOB'))
    cols=['ONS PCPS'] if lob in ('PREMIER SUPPORT','PREMIUM CARE') else ['ONS STANDARD'] if lob in ('STANDARD CONSUMER','STANDARD COMMERCIAL') else ['ONS STANDARD','ONS PCPS']
    ids={norm(v) for col in cols for v in loc[col] if txt(v)}
    if not is_pin and not ids:ids.update(active.loc[active.LOCATION.map(city).eq(key),'PUDO ID'].map(norm))
    result=active[active['PUDO ID'].map(norm).isin(ids)]
    if len(by_vendor)==1:
        common=result[result['PUDO ID'].eq(by_vendor.iloc[0]['PUDO ID'])]
        if common.empty:raise ValueError('The service location and ticket vendor point to different PUDOs. Check the service PIN.')
        return common
    return result

def resolve_entry(ticket,wo,serial,location,choice):
    src=current
    if src is None:raise ValueError('Waiting for the onsite and escalation masters. '+freshness)
    ticket,wo,serial,location=norm(ticket),txt(wo),norm(serial),txt(location)
    if not re.fullmatch(r'N[A-Z0-9]+',ticket) or not re.fullmatch(r'\d+',wo) or not re.fullmatch(r'[A-Z0-9-]+',serial):
        raise ValueError('Enter the NFU ticket number, numeric WO number, and serial number.')
    frame=snapshot_rows()
    match=frame[frame['Ticket Number'].map(norm)==ticket]
    if len(match)!=1:raise ValueError('This NFU ticket is absent from the current field-pending export.')
    record=match.iloc[0].to_dict()
    for key,val in [('Work Order',wo),('Machine Serial No',serial)]:
        if txt(record.get(key)) and norm(record[key])!=val:raise ValueError('The '+key+' differs from the record for this NFU ticket. Check the identifiers.')
    record.update({'Ticket Number':ticket,'Work Order':wo,'Machine Serial No':serial})
    pick=candidates(src,record,location)
    if pick.empty:raise ValueError('No active onsite PUDO found. Enter the service PIN or city from the service address.')
    if len(pick)>1 and not choice:return record,pick,None
    if choice:pick=pick[pick['PUDO ID'].map(norm)==norm(choice)]
    if len(pick)!=1:raise ValueError('Select one of the active PUDOs for this location.')
    site=pick.iloc[0]
    record.update({'Sub Vendor ID':'00'+site['ONS vendor  code'],
                   'Selected PUDO':site['PUDO ID'],'Service location':location})
    return record,pick,src.route(record)

def input_box(label,name,value,placeholder):
    return '<label>'+label+'<input required autocomplete="off" name="'+name+'" value="'+esc(value)+'" placeholder="'+placeholder+'"></label>'
def preview(plan):
    fields=''.join('<label>'+label+'<textarea readonly rows="'+str(2 if key!='body' else 9)+'">'+esc(plan[key])+'</textarea></label>' for label,key in [('To','to'),('Cc','cc'),('Subject','subject'),('Message','body')])
    return '<h3>'+esc(STAGES[plan['level']-1])+' · Email preview</h3>'+('<p class="notice" role="alert">'+esc(plan['warning'])+'</p>' if plan.get('warning') else '')+fields

def copy_buttons(plan):
    return '<p>'+''.join('<button type="button" data-copy="'+esc(plan[k])+'" onclick="copyField(this)">Copy '+label+'</button> ' for label,k in [('To','to'),('Cc','cc'),('Subject','subject'),('Message','body')])+'</p><script>function copyField(b){if(navigator.clipboard){navigator.clipboard.writeText(b.dataset.copy).then(()=>{b.textContent="Copied"}).catch(()=>copyFallback(b));}else{copyFallback(b);}}function copyFallback(b){const t=document.createElement("textarea");t.value=b.dataset.copy;document.body.appendChild(t);t.select();try{if(document.execCommand("copy"))b.textContent="Copied";}finally{t.remove();}}</script>'


# Local Outlook composition uses the same Display-first HTML signature method as
# FS Open Cases. Remote browsers never launch Outlook on the portal host.
def local_outlook_request(request):
    return (os.name=='nt' and request.client is not None and
            request.client.host in ('127.0.0.1','::1') and
            request.url.hostname in ('127.0.0.1','localhost','::1'))

def outlook_html(body):
    paragraphs=body.split('\n\n')
    return ''.join('<p class="MsoNormal" style="font-family:Aptos,Calibri,sans-serif;font-size:12pt;color:#000000;margin:0 0 '+('12pt' if i<len(paragraphs)-1 else '0')+' 0">'+esc(part).replace('\n','<br>')+'</p>' for i,part in enumerate(paragraphs))

LOCAL_OUTLOOK_PS = '$ErrorActionPreference=\'Stop\'\n$ProgressPreference=\'SilentlyContinue\'\ntry {\n[Console]::InputEncoding=[Text.Encoding]::UTF8\n[Console]::OutputEncoding=[Text.Encoding]::UTF8\n$p=[Console]::In.ReadToEnd() | ConvertFrom-Json\n$outlook=New-Object -ComObject Outlook.Application\n$ns=$outlook.GetNamespace(\'MAPI\')\n# Use an exact dashboard-account match when available. Otherwise let Outlook\n# select its own default sending account, as in the FS Open Cases dashboard.\n# This is a draft only: the operator must review the From field before Send.\n$accounts=@($ns.Accounts | Where-Object {$_.SmtpAddress -ieq ($p.user+\'@lenovo.com\')})\n$account=$null\nif($accounts.Count -eq 1){$account=$accounts[0]}\n$tag=\'http://schemas.microsoft.com/mapi/string/{00020386-0000-0000-C000-000000000046}/X-FS-Draft-ID\'\nif($p.resuming){\n    # A previous draft could have been saved in the default store rather than\n    # the dashboard login\'s store. Check every available Drafts folder once.\n    $folders=@{}\n    try {$f=$ns.GetDefaultFolder(16);$folders[$f.EntryID]=$f} catch {}\n    foreach($a in $ns.Accounts){try {$f=$a.DeliveryStore.GetDefaultFolder(16);$folders[$f.EntryID]=$f} catch {}}\n    foreach($f in $folders.Values){\n        $existingDraft=@($f.Items | Where-Object {try {$_.PropertyAccessor.GetProperty($tag) -ceq $p.nonce} catch {$false}}) | Select-Object -First 1\n        if($existingDraft){$existingDraft.Display($false);Write-Output \'EXISTING_DRAFT\';return}\n    }\n    Write-Output \'RESERVED_NO_DRAFT\';return\n}\n$mail=$outlook.CreateItem(0)\nif($null -ne $account){$mail.SendUsingAccount=$account}\n$mail.Subject=[string]$p.subject\n$mail.BodyFormat=2\n# Add one SMTP address per recipient, never a comma-separated string.\nforeach($address in $p.to){$recipient=$mail.Recipients.Add([string]$address);$recipient.Type=1}\nforeach($address in $p.cc){$recipient=$mail.Recipients.Add([string]$address);$recipient.Type=2}\nif(-not $mail.Recipients.ResolveAll()){throw \'Outlook could not resolve one or more recipients. No email was sent.\'}\n[void]$mail.ReplyRecipients.Add([string]$p.mailbox)\nif(-not $mail.ReplyRecipients.ResolveAll()){throw \'Shared FS reply address could not be resolved. No email was sent.\'}\n # Display first: Classic Outlook inserts the configured new-message signature.\n $mail.Display($false)\n $null=$mail.GetInspector\n $existing=[string]$mail.HTMLBody\n $bodyTag=[regex]::Match($existing,\'<body\\b[^>]*>\',[Text.RegularExpressions.RegexOptions]::IgnoreCase)\n # Keep the complete original document, including signature styles and inline image attachments.\n $signaturePresent=$false\n if ($bodyTag.Success) {\n   $inner=$existing.Substring($bodyTag.Index+$bodyTag.Length)\n   $visible=[Net.WebUtility]::HtmlDecode([regex]::Replace($inner,\'<[^>]+>\',\'\')).Replace([char]160,\' \').Trim()\n   $signaturePresent=($visible.Length -gt 0 -or $inner -match \'<img\\b\')\n }\n # Outlook sometimes finishes loading its signature shortly after Display.\n if (-not $signaturePresent) {\n   for ($i=0; $i -lt 10 -and -not $signaturePresent; $i++) {\n     Start-Sleep -Milliseconds 150\n     $existing=[string]$mail.HTMLBody\n     $bodyTag=[regex]::Match($existing,\'<body\\b[^>]*>\',[Text.RegularExpressions.RegexOptions]::IgnoreCase)\n     if ($bodyTag.Success) {\n       $inner=$existing.Substring($bodyTag.Index+$bodyTag.Length)\n       $visible=[Net.WebUtility]::HtmlDecode([regex]::Replace($inner,\'<[^>]+>\',\'\')).Replace([char]160,\' \').Trim()\n       $signaturePresent=($visible.Length -gt 0 -or $inner -match \'<img\\b\')\n     }\n   }\n }\n if ($bodyTag.Success) {\n   $pos=$bodyTag.Index+$bodyTag.Length\n   $inner=$existing.Substring($pos)\n   # Remove Outlook\'s blank compose paragraphs before the signature.\n   $empty=\'(?is)\\G\\s*(?:<p\\b[^>]*>(?:(?:</?(?:span|o:p|font|b|i)\\b[^>]*>|<br\\b[^>]*>|&nbsp;|&#160;|\\s))*?</p>\\s*)+\'\n   $containers=[regex]::Match($inner,\'(?is)^\\s*(?:<div\\b[^>]*>\\s*)*\')\n   $blanks=[regex]::new($empty).Match($inner,$containers.Length)\n   if ($blanks.Success) { $inner=$inner.Remove($blanks.Index,$blanks.Length) }\n   $existing=$existing.Substring(0,$pos)+$inner\n }\n $report=[string]$p.body\n if ($signaturePresent) { $report+=\'<p class="MsoNormal" style="margin:0">&nbsp;</p>\' }\n if ($bodyTag.Success) {\n   $mail.HTMLBody=$existing.Insert($bodyTag.Index+$bodyTag.Length,$report)\n } else {\n   $mail.HTMLBody=\'<html><body>\'+$report+$existing+\'</body></html>\'\n }\n\n $mail.PropertyAccessor.SetProperty($tag,[string]$p.nonce)\n $mail.Save()\n if ($null -eq $account) { Write-Output \'FS_ACCOUNT_MODE=DEFAULT\' } else { Write-Output \'FS_ACCOUNT_MODE=MATCHED\' }\n try { $actual=$mail.SendUsingAccount; if ($actual -and $actual.SmtpAddress) { Write-Output (\'FS_FROM=\'+$actual.SmtpAddress) } } catch {}\n if ($signaturePresent) { Write-Output \'SIGNATURE_PRESENT\' } else { Write-Output \'SIGNATURE_NOT_DETECTED\' }\n\n} catch {\n  [Console]::Error.WriteLine(\'FS_ERROR: \'+$_.Exception.Message)\n  exit 1\n}\n'

def local_outlook_draft(plan):
    import base64,subprocess
    if os.name!='nt':raise RuntimeError('Classic Outlook desktop requires Windows.')
    payload=dict(plan,body=outlook_html(plan['body']),to=mails(plan['to']).split('; '),cc=[x.strip() for x in plan['cc'].split(';') if x.strip()])
    payload['cc']=[address for address in payload['cc'] if address and address not in payload['to']]
    encoded=base64.b64encode(LOCAL_OUTLOOK_PS.encode('utf-16le')).decode('ascii')
    result=subprocess.run(['powershell.exe','-NoProfile','-STA','-EncodedCommand',encoded],input=json.dumps(payload,ensure_ascii=False).encode('utf-8'),capture_output=True,timeout=60,creationflags=getattr(subprocess,'CREATE_NO_WINDOW',0))
    if result.returncode:
        raw=result.stderr.decode('utf-8',errors='replace')
        marker=re.search(r'FS_ERROR:\s*([^\r\n<]+)',raw)
        if marker:detail=marker.group(1).strip()
        elif '#< CLIXML' in raw or '<Objs' in raw:
            import xml.etree.ElementTree as ET
            try:
                root=ET.fromstring(raw[raw.index('<Objs'):]);detail=' '.join((e.text or '').replace('_x000D_',' ').replace('_x000A_',' ').strip() for e in root.iter() if e.tag.endswith('}S') and e.get('S')=='Error')
            except (ValueError,ET.ParseError):detail='Classic Outlook could not prepare the draft. Check that Outlook is open and its profile is configured.'
        else:detail=raw.strip()
        raise RuntimeError(detail[:500] or 'Outlook could not open the draft.')
    status=result.stdout.decode('utf-8',errors='replace').strip().splitlines()
    for value in reversed(status):
        if value in ('SIGNATURE_PRESENT','SIGNATURE_NOT_DETECTED','EXISTING_DRAFT','RESERVED_NO_DRAFT'):
            return value, next((line[8:] for line in status if line.startswith('FS_FROM=')),''), 'FS_ACCOUNT_MODE=DEFAULT' in status
    raise RuntimeError('Outlook did not return a draft status. Check Outlook before trying again.')

def outlook_status(plan):
    try:
        result,sender,default=local_outlook_draft(plan)
        message={'SIGNATURE_PRESENT':'Outlook draft opened with separate resolved recipients and your configured signature. Review and click Send in Outlook.',
                'SIGNATURE_NOT_DETECTED':'Draft opened, but Outlook did not supply a default signature for your sending account. Set the New messages signature in Classic Outlook and check it before sending.',
                'EXISTING_DRAFT':'Your existing reserved Outlook draft was reopened. No duplicate draft was created.',
                'RESERVED_NO_DRAFT':'A prior draft is already reserved. Check open Outlook drafts and Sent Items. If the old draft was discarded without sending, release it below, then click Send Mail again.'}[result]
        if default:
            message+=' Outlook is using its configured default sending account'+(' ('+sender+')' if sender else '')+' because the dashboard login did not match an Outlook account. Verify From before clicking Send.'
        elif sender:message+=' From: '+sender+'. Verify before sending.'
        return message
    except Exception as e:
        return 'Outlook launch could not be verified: '+str(e)+'. Check Outlook before releasing this reserved draft; no automatic retry was made.'

def draft_panel(plan,ticket,status=""):
    content='<div id="outlook-actions" class="card"><h2>Outlook email ready</h2>'+preview(plan)
    if plan['resuming']:
        content+='<p class="notice">A draft is already reserved by you. Check your existing draft, Sent Items and the shared mailbox before opening another draft.</p>'
    if plan['level']==1:
        content+='<p class="notice" role="status">'+esc(status or 'For a new email on a remote PC, install the Classic Outlook connector from Outlook setup. Copy fields below only if needed.')+'</p>'
    else:
        content+='<p>Open the existing conversation in Outlook and use <strong>Reply All</strong> on the latest message. Do not create a new email for a reminder.</p><p>Previous Internet Message-ID: '+esc(plan['previous'])+'</p>'
    content+=copy_buttons(plan)
    hidden='<input type="hidden" name="nonce" value="'+esc(plan['nonce'])+'">'
    target='/manual-finish/'+quote(ticket,safe='')
    content+='<p>After sending, verify the copy in the shared FS mailbox before recording its Internet Message-ID.</p><form method="post" action="'+target+'">'+hidden+'<input required name="message_id" placeholder="&lt;message-id@domain&gt;"><button>Record verified sent copy</button></form>'
    content+='<form method="post" action="'+target+'" onsubmit="return confirm(\'Confirm the draft was never sent and has been discarded.\')">'+hidden+'<input type="hidden" name="cancel" value="true"><button>Release discarded, unsent draft</button></form></div>'
    return content

@app.get('/')
def compose(user=Depends(agent),ticket:str='',wo:str='',serial:str='',location:str='',pudo:str='',q:str=''):
    if q:return RedirectResponse('/search?q='+quote(q),303)
    return render_compose(user,ticket,wo,serial,location,pudo)

def render_compose(user,ticket='',wo='',serial='',location='',pudo='',panel='',notice=''):
    src=current
    query=txt(ticket or wo)
    fields='<form class="card" method="get" action="/"><h2>Find field-pending case</h2><div class="grid">'+input_box('NFU ticket number or WO number','ticket',query,'Enter either identifier')+'<label>Service city or PIN (optional)<input name="location" value="'+esc(location)+'"></label></div><button>Find PUDO</button></form>'
    if src is None:
        return shell('PUDO escalation',sidebar(user)+'<p class="notice" role="status">'+esc(freshness or 'Loading field-pending data…')+'</p><p>The dashboard checks Downloads every minute for updated field-only NFU exports, PIN masters and ASP escalation matrices. The December matrix is built in and saved internally.</p><a class="button" href="/">Refresh status</a><script>setTimeout(()=>location.reload(),5000)</script>')
    fields+='<p>'+esc(src.inbox_name)+' · '+str(len(src.pending))+' field-pending cases</p>'
    if getattr(src,'master_names',None):fields+='<p style="font-size:13px">PIN master: '+esc(src.master_names[0])+' · Escalation matrix: '+esc(src.master_names[1])+'</p>'
    if freshness:fields+='<p class="notice">'+esc(freshness)+' — cached data is read-only until the current sources validate.</p>'
    if notice:fields+='<p class="notice" role="alert">'+esc(notice)+'</p>'
    result=''
    if query:
        key=norm(query)
        frame=src.pending
        hits=frame[frame['Ticket Number'].map(norm).eq(key)|frame['Work Order'].map(norm).eq(key)]
        if hits.empty:return shell('PUDO escalation',sidebar(user)+fields+'<p class="notice">No match in this field-pending export. Check the NFU ticket or WO number.</p>')
        if len(hits)>1:
            links=''.join('<li><a href="/?'+esc(urlencode({'ticket':r['Ticket Number'],'location':location}))+'">'+esc(r['Ticket Number'])+' · '+esc(r['Machine Serial No'])+'</a></li>' for _,r in hits.iterrows())
            return shell('Select NFU ticket',sidebar(user)+fields+'<ul>'+links+'</ul>')
        entry=hits.iloc[0]
        ticket,wo,serial=entry['Ticket Number'],entry['Work Order'],entry['Machine Serial No']
        fields+='<p><strong>'+esc(ticket)+'</strong> · WO '+esc(wo)+' · Serial '+esc(serial)+' · '+esc(entry['Sub Vendor City'])+'</p>'
        try:
            record,sites,row=resolve_entry(ticket,wo,serial,location,pudo)
            hidden=''.join('<input type="hidden" name="'+k+'" value="'+esc(v)+'">' for k,v in [('ticket',ticket),('wo',wo),('serial',serial),('location',location)])
            if row is None:
                result='<section class="card"><h2>Select onsite PUDO</h2><form action="/">'+hidden+'<select required name="pudo"><option value="">Choose partner / PUDO</option>'+''.join('<option value="'+esc(r['PUDO ID'])+'">'+esc(r['PARTNER NAME'])+' · '+esc(r['LOCATION'])+' · '+esc(r['PUDO ID'])+'</option>' for _,r in sites.iterrows())+'</select> <button>Confirm PUDO</button></form></section>'
            else:
                site=sites.iloc[0];result='<section class="card"><h2>'+esc(site['PARTNER NAME'])+'</h2><p>'+esc(site['FS Partner'])+' · '+esc(site['LOCATION'])+' · <strong>'+esc(site['PUDO ID'])+'</strong></p><p>Matrix: '+esc(row.get('Matrix source','Not verified'))+' · Matrix city: '+esc(row.get('Matrix city',''))+' · Matrix PUDO: '+esc(row.get('Matrix PUDO',''))+' · Level 2: '+esc(row.get('L2 name',''))+'</p>'
                with closing(db()) as c:level=len(refs(c,norm(ticket)))+1
                try:
                    plan=prepare(row,level)
                except ValueError as error:
                    result+='<p class="notice" role="alert">'+esc(error)+'</p><button type="button" disabled style="opacity:.5;cursor:not-allowed">Send Mail</button><p>Sending is blocked until the required contacts are verified.</p>'
                else:
                    if not panel:
                        if freshness:
                            result+='<button type="button" disabled style="opacity:.5;cursor:not-allowed">Send Mail</button><p>Refresh the source files before sending.</p>'
                        else:
                            result+='<form method="post" action="/compose/send">'+hidden+'<input type="hidden" name="pudo" value="'+esc(site['PUDO ID'])+'"><button style="background:#13734c;padding:12px 24px;font-size:17px">Send Mail</button></form><p>Opens the prepared Outlook email for your review. No email is sent automatically.</p>'
                        result+=preview(plan)+copy_buttons(plan)
                    else:
                        result+='<p>Review the prepared email below.</p>'
                result+='</section>'
        except ValueError as e:result+='<p class="notice">'+esc(e)+'</p>'
    return shell('PUDO escalation',sidebar(user)+fields+result+panel)

@app.post('/compose/send')
def send_entry(request:Request,ticket:str=Form(),wo:str=Form(),serial:str=Form(),location:str=Form(''),pudo:str=Form(),user=Depends(agent)):
    try:
        if freshness:raise ValueError(freshness)
        rec,_,row=resolve_entry(ticket,wo,serial,location,pudo)
        if row is None:raise ValueError('Choose the onsite PUDO.')
        key=rec['Ticket Number']
        with closing(db()) as c,c:
            c.execute('BEGIN IMMEDIATE')
            prepare(row,len(refs(c,key))+1)
            old=c.execute('SELECT data FROM manual_cases WHERE ticket=?',(key,)).fetchone()
            held=c.execute('SELECT login FROM holds WHERE ticket=?',(key,)).fetchone()
            if held and held[0]!=user:raise ValueError('Draft reserved by '+held[0])
            if old and json.loads(old[0]).get('Selected PUDO')!=rec['Selected PUDO'] and (refs(c,key) or held):
                raise ValueError('This conversation already has a different PUDO. Review the existing chain.')
            c.execute('INSERT OR REPLACE INTO manual_cases VALUES(?,?)',(key,json.dumps(rec)))
        if not local_outlook_request(request) or (request.cookies.get('fs_outlook_mode')=='classic' and len(refs_for_ticket(key))>0):
            href='lenovofsnfu://case/'+quote(key,safe='')
            panel='<div id="outlook-actions" class="card"><h2>Outlook email ready</h2><p><a class="button" href="'+esc(href)+'">Open prepared Outlook draft</a></p><p>Requires the installed Classic Outlook connector. Review and send in Outlook.</p><a href="/setup">Outlook setup</a><script>window.addEventListener("load",function(){document.getElementById("outlook-actions").scrollIntoView({block:"start"});window.location.href='+json.dumps(href)+';});</script></div>'
        else:
            plan=reserve(key,'',user)
            status=outlook_status(plan) if plan['level']==1 and local_outlook_request(request) else ''
            panel=draft_panel(plan,key,status)
        return render_compose(user,key,wo,serial,location,pudo,panel=panel)
    except (ValueError,HTTPException) as e:
        return render_compose(user,ticket,wo,serial,location,pudo,notice=str(e.detail if isinstance(e,HTTPException) else e))

@app.get('/search')
def home(q:str='',user=Depends(agent)):
    nav=sidebar(user)
    src=current
    if src is None:return shell('Field clarification',nav+'<p>Waiting for Downloads import. '+esc(freshness)+'</p>')
    # Keep the pending queue as the default. Explicit searches cover every inbox status.
    rows=snapshot_rows() if q.strip() else src.pending.assign(Source=src.inbox_name)
    cols=['Ticket Number','Work Order','Machine Serial No','Sub Vendor City']
    terms=[x.strip() for x in re.split(r'[,;|\n\r\t]+',q) if x.strip()]
    # Space-separated identifiers are common when copying from Excel; preserve city phrases.
    terms=[term for item in terms for term in (item.split() if all(any(c.isdigit() for c in part) for part in item.split()) else [item])]
    terms=list(dict.fromkeys(terms));missing=[]
    if terms:
        values=rows[cols].fillna('').astype(str).apply(lambda col:col.str.strip().str.casefold())
        mask=pd.Series(False,index=rows.index)
        for term in terms:
            key=term.casefold()
            hits=values.apply(lambda col:col.str.contains(key,regex=False)).any(axis=1)
            if not hits.any():missing.append(term)
            mask|=hits
        rows=rows.loc[mask]
    body=nav+'<p>Loaded NFU Inbox: <strong>'+esc(src.inbox_name)+'</strong> · '+str(len(src.inbox))+' tickets · '+str(len(src.pending))+' pending clarification</p>'
    if freshness:body+='<p>'+esc(freshness)+'</p>'
    body+='<form><label for="q">Search by WO, NFU ticket, serial number or city</label><textarea id="q" name="q" rows="2" placeholder="Paste one or more WOs, separated by spaces, commas or new lines">'+esc(q)+'</textarea><button>Search</button> &nbsp; <a href="/search">Clear search</a></form>'
    if missing:body+='<p><b>Missing from the loaded field-pending export:</b> '+esc(', '.join(missing))+'</p>'
    body+='<p>'+str(len(rows))+(' matching tickets' if terms else ' pending tickets')+'</p><table><tr><th>NFU ticket</th><th>WO</th><th>Serial</th><th>City</th><th>Status</th><th>Source</th></tr>'
    pending=set(src.pending['Ticket Number'])
    for _,r in rows.iterrows():
        ticket=r['Ticket Number'];label=esc(ticket)
        label='<a href="/?'+esc(urlencode({'ticket':ticket,'wo':r['Work Order'],'serial':r['Machine Serial No']}))+'">'+label+'</a>'
        body+='<tr><td>'+label+'</td>'+''.join('<td>'+esc(r[c])+'</td>' for c in (*cols[1:],'Ticket Status','Source'))+'</tr>'
    return shell('Field clarification',body+'</table>')
@app.get('/case/{ticket}')
def detail(ticket:str,pin:str='',user=Depends(agent)):
    frame=snapshot_rows()
    matches=frame[frame['Ticket Number']==ticket]
    if matches.empty:return RedirectResponse('/?ticket='+quote(ticket),303)
    r=matches.iloc[0]
    with closing(db()) as c:saved=c.execute('SELECT data FROM manual_cases WHERE ticket=?',(ticket,)).fetchone()
    old=json.loads(saved[0]) if saved else {}
    return RedirectResponse('/?'+urlencode({'ticket':ticket,'wo':r['Work Order'],'serial':r['Machine Serial No'],'location':pin or old.get('Service location',''),'pudo':old.get('Selected PUDO','')}),303)
@app.get('/queue')
def queue(user=Depends(connector_agent)):
    if current is None:raise HTTPException(503,'Waiting for Downloads import')
    return current.pending[['Ticket Number','Work Order','Machine Serial No']].to_dict('records')
@app.post('/reserve/{ticket}')
def reserve(ticket:str,pin:str='',user=Depends(connector_agent)):
    r=lookup(ticket,pin)
    if freshness:raise HTTPException(409,freshness)
    with closing(db()) as c,c:
        c.execute('BEGIN IMMEDIATE'); history=refs(c,ticket)
        try:plan=prepare(r,len(history)+1)
        except ValueError as e:raise HTTPException(409,str(e))
        held=c.execute('SELECT login,level,nonce FROM holds WHERE ticket=?',(ticket,)).fetchone()
        if held and held[0]!=user:raise HTTPException(409,'Draft reserved by '+held[0])
        nonce=held[2] if held else secrets.token_urlsafe(20)
        if not held:c.execute('INSERT INTO holds VALUES(?,?,?,?,?)',(ticket,user,plan['level'],nonce,datetime.now(timezone.utc).isoformat()))
    return dict(**plan,resuming=bool(held),nonce=nonce,mailbox=MAILBOX,previous=history[-1][3] if history else '',user=user)
@app.post('/finish/{ticket}')
def finish(ticket:str,nonce:str=Form(),message_id:str=Form(''),cancel:bool=Form(False),user=Depends(connector_agent)):
    with closing(db()) as c,c:
        c.execute('BEGIN IMMEDIATE')
        hold=c.execute('SELECT level FROM holds WHERE ticket=? AND nonce=? AND login=?',(ticket,nonce,user)).fetchone()
        if not hold:raise HTTPException(409,'Draft already closed or reserved by a different login')
        if not cancel:
            if len(message_id)<5 or len(message_id)>1000:raise HTTPException(422,'Missing sent-message reference')
            c.execute('INSERT INTO history VALUES(?,?,?,?,?)',(ticket,hold[0],user,datetime.now(timezone.utc).isoformat(),message_id))
        c.execute('DELETE FROM holds WHERE ticket=?',(ticket,))
    return {'status':'Released' if cancel else 'Sent copy recorded'}

CONNECTOR={
'Register_FS_Outlook.ps1': r"""param([Parameter(Mandatory=$true)][uri]$InternalPortal)
$ErrorActionPreference='Stop'
if($InternalPortal.Scheme -ne 'https' -and -not ($InternalPortal.Scheme -eq 'http' -and $InternalPortal.IsLoopback)){throw 'Enter your internal HTTPS portal URL.'}
$dir=Join-Path $env:LOCALAPPDATA 'LenovoFS\NFU'
New-Item $dir -ItemType Directory -Force | Out-Null
Copy-Item (Join-Path $PSScriptRoot 'FS_Outlook.ps1') $dir -Force
$InternalPortal.AbsoluteUri | Set-Content (Join-Path $dir 'portal.txt')
$key='HKCU:\Software\Classes\lenovofsnfu'
New-Item "$key\shell\open\command" -Force | Out-Null
Set-Item $key -Value 'URL: FS NFU Outlook'
New-ItemProperty $key -Name 'URL Protocol' -Value '' -Force | Out-Null
$cmd='"'+$PSHOME+'\powershell.exe" -NoProfile -File "'+$dir+'\FS_Outlook.ps1" -CaseUrl "%1"'
Set-Item "$key\shell\open\command" -Value $cmd
""",
'FS_Outlook.ps1': r"""# Run on the agent's Windows desktop with Classic Outlook and the shared mailbox.
param([Parameter(Mandatory=$true)][string]$CaseUrl)
$ErrorActionPreference='Stop'
if ($CaseUrl -notmatch '^lenovofsnfu://case/(N[A-Za-z0-9]+)(?:[?]pin=([0-9]{6}))?/?$') { throw 'Invalid NFU case link.' }
$Ticket=$Matches[1];$Pin=[string]$Matches[2]
$Portal=[uri]((Get-Content (Join-Path $PSScriptRoot 'portal.txt') -Raw).Trim())
if ($Portal.Scheme -ne 'https' -and -not ($Portal.Scheme -eq 'http' -and $Portal.IsLoopback)) { throw 'Use the internal HTTPS portal URL.' }
$credential=Get-Credential -Message 'Sign in with your individual FS dashboard login.'
$basic=[Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes($credential.UserName+':'+$credential.GetNetworkCredential().Password))
$hdr=@{Authorization=('Basic '+$basic)}
$base=$Portal.AbsoluteUri.TrimEnd('/')
$id=[uri]::EscapeDataString($Ticket)
$ol=New-Object -ComObject Outlook.Application
$ns=$ol.GetNamespace('MAPI')
$account=@($ns.Accounts | Where-Object {$_.SmtpAddress -ieq ($credential.UserName+'@lenovo.com')})
if ($account.Count -ne 1) {
    $available=@($ns.Accounts | Where-Object {$_.SmtpAddress})
    if ($available.Count -eq 0) {throw 'No Outlook sending accounts found. Open Classic Outlook and configure your account.'}
    Write-Host 'Dashboard login differs from your Outlook profile. Select your own sending account:'
    for ($i=0;$i -lt $available.Count;$i++){Write-Host (('{0}. {1}' -f ($i+1),$available[$i].SmtpAddress))}
    $choice=Read-Host 'Enter account number, or press Enter to cancel'
    $number=0
    if (-not [int]::TryParse($choice,[ref]$number) -or $number -lt 1 -or $number -gt $available.Count){return}
    $account=@($available[$number-1])
}
$group=$ns.CreateRecipient('-BLR_CEC_FS_Team@lenovo.com')
if (-not $group.Resolve()) {throw 'Shared FS mailbox could not be resolved.'}
$inbox=$ns.GetSharedDefaultFolder($group,6)
$plan=Invoke-RestMethod -Method Post -Uri ($base+'/reserve/'+$id+'?pin='+[uri]::EscapeDataString($Pin)) -Headers $hdr
function CaseItems {
    # Restrict the scan to this ticket and then check the conversation identity.
    $subject=$Ticket.Replace("'","''")
    $items=$inbox.Items.Restrict(('@SQL="urn:schemas:httpmail:subject" like ''%{0}%''' -f $subject))
    $items.Sort('[ReceivedTime]',$true)
    return @($items)
}
function MsgId($item) {
    try{return $item.PropertyAccessor.GetProperty('http://schemas.microsoft.com/mapi/proptag/0x1035001F')}
    catch{return $item.PropertyAccessor.GetProperty('http://schemas.microsoft.com/mapi/proptag/0x1035001E')}
}
function Smtp($item) {
    if ($item.SenderEmailType -eq 'EX') {return $item.Sender.GetExchangeUser().PrimarySmtpAddress}
    return $item.SenderEmailAddress
}
function RecordCopy($item) {
    $res=Invoke-RestMethod -Method Post -Uri ($base+'/finish/'+$id) -Headers $hdr -Body @{nonce=$plan.nonce;message_id=(MsgId $item)}
    Write-Host $res.status
}
$tag='http://schemas.microsoft.com/mapi/string/{00020386-0000-0000-C000-000000000046}/X-FS-Draft-ID'
function IsCopy($item) {
    try {
        $value=$item.PropertyAccessor.GetProperty($tag)
        return ($value -ceq $plan.nonce -and (Smtp $item) -ieq $account[0].SmtpAddress)
    } catch {return $false}
}
$items=@(CaseItems)
$existing=@($items | Where-Object {IsCopy $_})
if ($existing.Count -gt 0){RecordCopy $existing[0];return}
if ($plan.resuming) {
    $drafts=$account[0].DeliveryStore.GetDefaultFolder(16)
    $pendingDraft=@($drafts.Items | Where-Object {
        try {$_.PropertyAccessor.GetProperty($tag) -ceq $plan.nonce} catch {$false}
    }) | Select-Object -First 1
    if ($pendingDraft) {$pendingDraft.Display($false)}
    Write-Host 'A draft is already reserved. Check your open drafts, Sent Items, and the shared Inbox before any retry.'
    $choice=Read-Host 'Press Enter to check delivery again, or type NO-SEND only after confirming the draft was never sent and has been discarded'
    if ($choice -ceq 'NO-SEND') {
        Invoke-RestMethod -Method Post -Uri ($base+'/finish/'+$id) -Headers $hdr -Body @{nonce=$plan.nonce;cancel='true'}
    } else {
        $copy=@(CaseItems | Where-Object {IsCopy $_}) | Select-Object -First 1
        if ($copy) {RecordCopy $copy} else {Write-Warning 'Shared delivery still pending; reservation retained.'}
    }
    return
}
if ($plan.level -gt 1) {
    $previous=@($items | Where-Object {(MsgId $_) -eq $plan.previous}) | Select-Object -First 1
    if (-not $previous) {throw 'Previous shared message is unavailable. Keep the reservation and restore that conversation to the shared Inbox.'}
    $latest=@($items | Where-Object {$_.ConversationID -eq $previous.ConversationID}) | Select-Object -First 1
    if ($latest.EntryID -ne $previous.EntryID) {
        $latest.Display($false)
        if ((Read-Host 'New activity on this conversation. Still pending after review? Type YES to continue') -cne 'YES') {
            Invoke-RestMethod -Method Post -Uri ($base+'/finish/'+$id) -Headers $hdr -Body @{nonce=$plan.nonce;cancel='true'};return
        }
    }
    $msg=$latest.ReplyAll()
} else {
    if ($items.Count -gt 0) {throw 'An earlier matching email exists. Reconcile its sent history before preparing a first email.'}
    $msg=$ol.CreateItem(0);$msg.Subject=$plan.subject;$msg.BodyFormat=2
}
$msg.SendUsingAccount=$account[0]
# Keep the thread and enforce the current To/Cc plan. Existing unrelated recipients are preserved.
function SetRecipient([string]$address,[int]$kind) {
    if (-not $address.Trim()) { return }
    foreach ($existing in $msg.Recipients) {
        $smtp=$existing.Address
        if ($existing.AddressEntry -and $existing.AddressEntry.Type -eq 'EX') {
            try {$smtp=$existing.AddressEntry.PropertyAccessor.GetProperty('http://schemas.microsoft.com/mapi/proptag/0x39FE001E')} catch {}
        }
        if ($smtp -ieq $address.Trim()) {$existing.Type=$kind;return}
    }
    $added=$msg.Recipients.Add($address.Trim());$added.Type=$kind
}
foreach ($address in ($plan.to -split ';')) {SetRecipient $address 1}
foreach ($address in ($plan.cc -split ';')) {SetRecipient $address 2}
[void]$msg.ReplyRecipients.Add($plan.mailbox)
if (-not $msg.Recipients.ResolveAll()) {throw 'Review unresolved Outlook recipients.'}
$msg.Display($false)
$editor=$msg.GetInspector.WordEditor
$body=$plan.body.Replace("`r",'').Replace("`n","`r") + "`r`r"
$editor.Range(0,0).InsertBefore($body)
$msg.PropertyAccessor.SetProperty($tag,$plan.nonce)
$msg.Save()
Write-Host 'Review From, signature and recipients. Click Send in Outlook. Then return here.'
$answer=Read-Host 'Press Enter after sending, or type DISCARDED if you discarded the draft'
if ($answer -ceq 'DISCARDED') {
    Invoke-RestMethod -Method Post -Uri ($base+'/finish/'+$id) -Headers $hdr -Body @{nonce=$plan.nonce;cancel='true'};return
}
for ($i=0;$i -lt 25;$i++) {
    $copy=@(CaseItems | Where-Object {IsCopy $_}) | Select-Object -First 1
    if ($copy){RecordCopy $copy;return}
    Start-Sleep -Seconds 2
}
Write-Warning 'Delivery copy has not appeared in the shared mailbox. Keep this ticket reserved and rerun this check; do not send again.'
""",
}
CONTACTS={'jayaram':'Jayaram · reminder 3', 'resq:RAMESH SENGUNTHAR':'ResQ · Ramesh Sengunthar (L2)'}
for partner in ['CONSERVE','SYSNET','Wipro','TATA','TVSE','ResQ','JETKING']:
    CONTACTS['management:'+partner]=partner+' · partner management'
for manager_name in ['Karthikeyan A1','Sameer Kale','Neeraj Kumar Bora']:
    CONTACTS['manager:'+norm(manager_name)]='Vendor manager · '+manager_name

@app.middleware('http')
async def same_origin(request:Request,call_next):
    if request.method=='POST' and (request.headers.get('sec-fetch-site')=='cross-site' or
            (request.headers.get('origin') and urlsplit(request.headers['origin']).netloc.lower()!=request.headers.get('host','').lower())):
        return Response('Cross-site form rejected',status_code=403)
    reply=await call_next(request)
    reply.headers['Cache-Control']='no-store'
    reply.headers['X-Frame-Options']='DENY'
    reply.headers['X-Content-Type-Options']='nosniff'
    return reply

def admin(user=Depends(agent)):
    if user!=ADMIN:raise HTTPException(403,'Admin access required.')
    return user

@app.get('/admin')
def admin_page(user=Depends(admin)):
    entries={'jayaram':'jr4@lenovo.com',**settings()}
    content=account_bar(user)+'<p><a href="/">Field clarification</a></p><h2>Onsite contact overrides</h2><p>Enter a verified address for a missing contact. The source workbook takes priority when it contains an email.</p>'
    for key,label in CONTACTS.items():
        content+='<form action="/admin/contact" method="post"><input type="hidden" name="key" value="'+esc(key)+'"><label>'+esc(label)+' <input name="email" type="email" value="'+esc(entries.get(key,''))+'"></label> <button>Save</button></form>'
    content+='<h2>Dashboard accounts</h2><table><tr><th>Username</th><th>Role</th></tr>'
    with closing(db()) as c:
        for (login,) in c.execute('SELECT login FROM users ORDER BY login'):
            content+='<tr><td>'+esc(login)+'</td><td>'+('Administrator' if login==ADMIN else 'FS user')+'</td></tr>'
    return shell('Administration',content+'</table>')

@app.post('/admin/contact')
def contact(key:str=Form(),email:str=Form(''),user=Depends(admin)):
    if key not in CONTACTS:raise HTTPException(400,'Choose a listed contact.')
    email=email.strip().lower()
    if email and not re.fullmatch(r'[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}',email):
        raise HTTPException(422,'Enter a complete verified email address.')
    with closing(db()) as c,c:
        if email:c.execute('INSERT OR REPLACE INTO contacts VALUES(?,?)',(key,email))
        else:c.execute('DELETE FROM contacts WHERE key=?',(key,))
    return RedirectResponse('/admin',status_code=303)

@app.get('/setup')
def setup(user=Depends(agent)):
    return shell('Outlook setup',account_bar(user)+'<form method="post" action="/outlook-mode"><label>Draft method <select name="mode"><option value="browser">Local Classic Outlook / browser-assisted replies</option><option value="classic">Installed Classic Outlook connector</option></select></label> <button>Use this method</button></form><h2>Classic Outlook for Windows</h2><p>Download the desktop connector on each agent PC and extract both scripts into one folder. In Windows PowerShell, run the registration script using your internal HTTPS dashboard URL.</p><p><a href="/connector.zip">Download Outlook connector</a></p><pre>.\\Register_FS_Outlook.ps1 -InternalPortal "https://YOUR-INTERNAL-PORTAL"</pre><p>Open a ticket and choose Prepare in Outlook. Review the sending account, its signature, and recipients before clicking Send. Set a default signature for both new messages and replies.</p><h2>Browser-assisted Outlook</h2><p>On the local Windows host, Send Mail opens Classic Outlook directly using the configured signature. If the dashboard login is different from your Outlook account, Outlook uses its configured default account. Verify the From field before sending. For remote access, install the connector; for browser-assisted reminders, use the ticket. Open the shared conversation, reply using your own account, and record the sent message after verifying its copy in the shared mailbox.</p>')

@app.post('/outlook-mode')
def set_mode(mode:str=Form(),user=Depends(agent)):
    resp=RedirectResponse('/',303)
    resp.set_cookie('fs_outlook_mode','classic' if mode=='classic' else 'browser',samesite='lax',httponly=True,max_age=31536000)
    return resp

@app.get('/connector.zip')
def connector(user=Depends(agent)):
    stream=io.BytesIO()
    with zipfile.ZipFile(stream,'w',compression=zipfile.ZIP_DEFLATED) as bundle:
        for name,source in CONNECTOR.items():bundle.writestr(name,source.replace('\n','\r\n').encode('utf-8-sig'))
    return Response(stream.getvalue(),media_type='application/zip',headers={'Content-Disposition':'attachment; filename=FS_Outlook_Connector.zip'})

@app.post('/manual/{ticket}')
def manual(request:Request,ticket:str,pin:str=Form(''),user=Depends(agent)):
    p=reserve(ticket,pin,user)
    body=account_bar(user)+'<p><a href="/case/'+quote(ticket,safe='')+'">Ticket</a></p><h2>'+STAGES[p['level']-1]+'</h2>'
    if p['resuming']:body+='<p>This draft is already reserved by you. Check your drafts and sent mail before preparing anything else.</p>'
    if p['level']>1:
        body+='<p>Open the existing message in the shared FS mailbox. Check for a reply, choose Reply All on the latest message in the same conversation, and select your own From account.</p><p>Previous Internet Message-ID: '+esc(p['previous'])+'</p>'
    else:
        body+='<p>Check the shared FS mailbox for an existing conversation. For a new case, compose from your own Outlook account and use the shared mailbox as the reply address.</p>'
    body+='<p><strong>'+esc(p['subject'])+'</strong></p>'+''.join('<p>'+esc(line)+'</p>' for line in p['body'].split('\n\n'))
    if p['level']==1:
        body+='<p class="notice">'+esc(outlook_status(p) if local_outlook_request(request) else 'Use the Classic Outlook desktop connector or copy the verified email fields.')+'</p>'+preview(p)+copy_buttons(p)
    else:
        for label,k in [('To','to'),('Cc','cc'),('Message','body')]:
            body+='<button type="button" data-copy="'+esc(p[k])+'" onclick="navigator.clipboard.writeText(this.dataset.copy)">Copy '+label+'</button> '
    body+='<p>After sending, verify the copy in the shared FS mailbox and record its Internet Message-ID below.</p>'
    hidden='<input type="hidden" name="nonce" value="'+esc(p['nonce'])+'">'
    target='/manual-finish/'+quote(ticket,safe='')
    body+='<form method="post" action="'+target+'">'+hidden+'<input required name="message_id" placeholder="&lt;message-id@domain&gt;"><button>Record verified sent copy</button></form>'
    body+='<form method="post" action="'+target+'">'+hidden+'<input type="hidden" name="cancel" value="true"><button>Release discarded, unsent draft</button></form>'
    return shell('Browser-assisted Outlook',body)

@app.post('/manual-finish/{ticket}')
def manual_finish(ticket:str,nonce:str=Form(),message_id:str=Form(''),cancel:bool=Form(False),user=Depends(agent)):
    if not cancel and not re.fullmatch(r'<[^<>\s]+@[^<>\s]+>',message_id.strip()):
        raise HTTPException(422,'Paste the Internet Message-ID including angle brackets.')
    finish(ticket,nonce,message_id.strip(),cancel,user)
    return RedirectResponse('/case/'+quote(ticket,safe=''),status_code=303)

def main():
    import uvicorn
    parser=argparse.ArgumentParser(description='FS Field Clarification dashboard')
    parser.add_argument('--accounts',type=Path,help='Private credentials workbook for first launch')
    parser.add_argument('--host',default='127.0.0.1')
    parser.add_argument('--port',type=int,default=8511)
    parser.add_argument('--certfile');parser.add_argument('--keyfile')
    args=parser.parse_args()
    if bool(args.certfile)!=bool(args.keyfile):parser.error('Provide both TLS certificate and key.')
    if args.host not in ('127.0.0.1','::1','localhost') and not args.certfile:
        parser.error('For team access supply the internal TLS certificate and key, or use a TLS proxy to the loopback address.')
    if args.accounts:import_accounts(args.accounts)
    with closing(db()) as c:
        if not c.execute('SELECT 1 FROM users WHERE login=?',(ADMIN,)).fetchone():
            parser.error('First launch: add --accounts FS_NFU_Private_Logins.xlsx')
    if args.host in ('localhost','127.0.0.1') and os.name=='nt':
        import webbrowser
        scheme='https' if args.certfile else 'http'
        threading.Timer(1.5,webbrowser.open,args=(f'{scheme}://{args.host}:{args.port}/',)).start()
    uvicorn.run(app,host=args.host,port=args.port,ssl_certfile=args.certfile,ssl_keyfile=args.keyfile)

if __name__=='__main__':main()
