"""Local workshop dashboard. The workbook is the sole data store."""
import sys
from pathlib import Path
ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT / 'dependencies.zip'))
import hashlib
import json
import math
import os
import secrets
import tempfile
import threading
import time
import webbrowser
from datetime import date, datetime
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from io import BytesIO
from openpyxl import load_workbook
from copy import copy
from pprint import pformat


def format_book(w):
    for sheet in w:
        for row in sheet.iter_rows():
            for cell in row:
                if cell.value is None: continue
                font=copy(cell.font); font.sz=14; cell.font=font
                alignment=copy(cell.alignment); alignment.wrap_text=True; cell.alignment=alignment
            sheet.row_dimensions[row[0].row].height=max(sheet.row_dimensions[row[0].row].height or 0, 68)
        for dim in sheet.column_dimensions.values():
            dim.width=max(20, (dim.width or 13)*1.8)

def sync_prices(w):
    sheet=w['Қызмет түрлері']
    rate=float(w['ҚОРТЫНДЫ']['B3'].value)
    prices={r[0]: {'service': r[1], 'price': r[3], 'planned_price': math.floor(r[3]*(1+rate)+0.5)} for r in list(sheet.values)[4:] if isinstance(r[0],int)}
    target=ROOT / 'prices.py'
    tmp=target.with_suffix('.tmp')
    tmp.write_text('# Generated from Excel\nPRICES = '+pformat(prices,sort_dicts=False)+"\n\nif __name__ == '__main__':\n    for item in PRICES.values():\n        print(item['service'], '|', item['price'], 'KZT |', item['planned_price'], 'KZT')\n",encoding='utf-8')
    os.replace(tmp,target)


BOOK = ROOT / 'data' / 'Avtoservis.xlsx'
TOKEN = secrets.token_urlsafe(24)
LOCK = threading.Lock()
PRINT_LOCK = threading.Lock()
SESSIONS = {}
try:
    from local_config import ADMIN_PASSWORD as LOCAL_ADMIN_PASSWORD, CLIENT_PASSWORD as LOCAL_CLIENT_PASSWORD
except ImportError:
    LOCAL_ADMIN_PASSWORD = LOCAL_CLIENT_PASSWORD = None
ADMIN_PASSWORD = os.environ.get('ADMIN_PASSWORD') or LOCAL_ADMIN_PASSWORD
CLIENT_PASSWORD = os.environ.get('CLIENT_PASSWORD') or LOCAL_CLIENT_PASSWORD
if not ADMIN_PASSWORD or not CLIENT_PASSWORD:
    raise RuntimeError('ADMIN_PASSWORD және CLIENT_PASSWORD environment variables орнатыңыз.')
USERS = {
    'admin': {'password': ADMIN_PASSWORD, 'role': 'admin', 'name': 'Әкімші'},
    'client': {'password': CLIENT_PASSWORD, 'role': 'client', 'name': 'Клиент'},
}
# header, date, money and whole-number columns use zero-based indexes
TABLES = {
    'income': ('Кірістер', 8, [1], [6], []),
    'expenses': ('Шығыстар', 7, [1], [5], []),
    'services': ('Қызмет түрлері', 5, [], [3], []),
    'staff': ('Қызметкерлер', 7, [], [5], [4]),
    'clients': ('Клиенттер', 7, [5], [4], [3]),
    'cars': ('Автокөліктер', 8, [], [], [5]),
}

class Conflict(ValueError):
    pass

def console_snapshot(w, reason='Excel деректері жүктелді'):
    """Show the workbook data in PyCharm's Run console."""
    with PRINT_LOCK:
        print('\n' + '=' * 92, flush=True)
        print('MOTOR DESK  |  ' + reason, flush=True)
        print('=' * 92, flush=True)
        for sheet_name, count, limit in (
            ('Кірістер', 8, 10), ('Клиенттер', 7, 10),
            ('Қызмет түрлері', 5, 10), ('Автокөліктер', 8, 10),
        ):
            sheet = w[sheet_name]
            headers = [str(c.value or '') for c in sheet[4][:count]]
            rows = [row[:count] for row in list(sheet.values)[4:] if isinstance(row[0], int)]
            print(f'\n[{sheet_name}]  Барлығы: {len(rows)} жазба. Алғашқы {min(limit,len(rows))} жазба:', flush=True)
            print(' | '.join(headers), flush=True)
            for row in rows[:limit]:
                shown=[]
                for value in row:
                    if isinstance(value, (date, datetime)): value=value.strftime('%Y-%m-%d')
                    shown.append(str(value if value is not None else '—'))
                print(' | '.join(shown), flush=True)
        print('\nТолық деректер сайтта көрсетіледі. Excel өзгерсе, бұл тізім автоматты жаңарады.\n', flush=True)

def watch_book():
    """Reflect changes saved directly from Excel in the Python console."""
    stamp = BOOK.stat().st_mtime_ns if BOOK.exists() else 0
    while True:
        time.sleep(1)
        try:
            current = BOOK.stat().st_mtime_ns
            if current != stamp:
                stamp = current
                time.sleep(.15)
                workbook = load_workbook(BOOK)
                sync_python_data(workbook)
                console_snapshot(workbook, 'Excel файлы өзгерді')
        except (FileNotFoundError, PermissionError, OSError):
            pass

def revision(data):
    return hashlib.sha256(data).hexdigest()

def state(w, rev, account):
    summary = w['ҚОРТЫНДЫ']
    rate = float(summary['B3'].value)
    salary = sum(row[5] or 0 for row in list(w['Қызметкерлер'].values)[4:] if isinstance(row[0],int))
    result = {}
    for key, (name, count, dates, _, _) in TABLES.items():
        sheet = w[name]
        rows = []
        for row in list(sheet.values)[4:]:
            if not isinstance(row[0], int):
                continue
            values = list(row[:count])
            locked = []
            for i,v in enumerate(values):
                if isinstance(v, (date, datetime)):
                    values[i] = v.strftime('%Y-%m-%d')
                elif isinstance(v,str) and v.startswith('='):
                    if key=='expenses' and i==5 and v=="=SUM('Қызметкерлер'!F:F)": values[i]=salary
                    elif key=='services' and i==4: values[i]=math.floor(values[3]*(1+rate)+0.5)
                    else: raise ValueError('Қолдау көрсетілмейтін формула бар кесте: '+name+' (№ '+str(row[0])+').')
                    locked.append(i)
            rows.append({'v':values,'locked':locked})
        result[key]={'headers':[c.value for c in sheet[4][:count]],'rows':rows}
    if account['role'] == 'client':
        result = {key: result[key] for key in ('services', 'clients', 'cars')}
    return dict(
        tables=result, year=summary['B2'].value, rate=rate, rev=rev,
        token=TOKEN if account['role'] == 'admin' else None,
        role=account['role'], user=account['name'], can_edit=account['role'] == 'admin'
    )

def sync_python_data(w):
    """Export current Excel tables to a readable Python module for PyCharm."""
    tables = state(w, '', {'role':'admin', 'name':'Әкімші'})['tables']
    exported = {
        key: [dict(zip(table['headers'], row['v'])) for row in table['rows']]
        for key, table in tables.items()
    }
    variables = {
        'income':'KIRISTER', 'expenses':'SHYGYSTAR', 'services':'KYZMET_BAGALARY',
        'staff':'KYZMETKERLER', 'clients':'KLIENTTER', 'cars':'AVTOKOLIKTER'
    }
    lines = [
        '# Бұл файл Excel-ден автоматты жасалады.',
        '# Қолмен өзгертпеңіз: data/Avtoservis.xlsx файлын немесе сайтты өзгертіңіз.',
        'from pprint import pprint', ''
    ]
    for key, variable in variables.items():
        lines.append(f'{variable} = {pformat(exported[key], sort_dicts=False, width=140)}')
        lines.append('')
    lines += [
        'BARLYK_DEREK = {',
        "    'Кірістер': KIRISTER, 'Шығыстар': SHYGYSTAR,",
        "    'Қызмет бағалары': KYZMET_BAGALARY, 'Қызметкерлер': KYZMETKERLER,",
        "    'Клиенттер': KLIENTTER, 'Автокөліктер': AVTOKOLIKTER,",
        '}', '',
        "if __name__ == '__main__':",
        '    for bolim, jazbalar in BARLYK_DEREK.items():',
        "        print(f'\\n=== {bolim}: {len(jazbalar)} жазба ===')",
        '        pprint(jazbalar)', ''
    ]
    target = ROOT / 'excel_data.py'
    tmp = target.with_suffix('.tmp')
    tmp.write_text('\n'.join(lines), encoding='utf-8')
    os.replace(tmp, target)

def number(value, integer=False):
    n=float(value)
    if not math.isfinite(n) or not 0<=n<=10**12 or integer and not n.is_integer():
        raise ValueError('Нөл немесе оң сан енгізіңіз.')
    return int(n) if integer else round(n,2)

def update(payload):
    raw=BOOK.read_bytes()
    if payload.get('rev')!=revision(raw): raise Conflict('Excel файлы өзгерді. Бетті жаңартып, өзгерісті қайта енгізіңіз.')
    w=load_workbook(BytesIO(raw))
    if payload.get('table')=='settings':
        rate=number(payload['rate'])
        year=number(payload['year'],True)
        if rate>500 or not 1900<=year<=9998: raise ValueError('Жылды және үстеме мөлшерін (0–500%) тексеріңіз.')
        w['ҚОРТЫНДЫ']['B2']=year
        w['ҚОРТЫНДЫ']['B3']=rate/100
    else:
        key=payload['table']
        name,count,dates,money,integers=TABLES[key]
        s=w[name]
        row_id=payload.get('id')
        ids={s.cell(r,1).value:r for r in range(5,s.max_row+1) if isinstance(s.cell(r,1).value,int)}
        if row_id is None:
            r=s.max_row+1
            s.cell(r,1,max(ids,default=0)+1)
        else:
            r=ids[row_id]
        values=payload['values']
        if len(values)!=count: raise ValueError('Өрістер саны сәйкес келмейді.')
        for i in range(1,count):
            cell=s.cell(r,i+1)
            if key=='services' and i==4:
                cell.value=f"=ROUND(D{r}*(1+'ҚОРТЫНДЫ'!$B$3),0)"
                continue
            if cell.data_type=='f':continue
            v=values[i]
            if i in dates:
                cell.value=date.fromisoformat(v) if v else None
                cell.number_format='dd.mm.yyyy'
            elif i in money+integers:cell.value=number(v,i in integers)
            else:
                value=str(v or '').strip()
                if len(value)>500:raise ValueError('Мәтін 500 таңбадан аспауы керек.')
                if not value and i==(2 if key in ('income','expenses') else 1):raise ValueError('Атауды немесе аты-жөнін енгізіңіз.')
                cell.value=value
                cell.data_type='s'
    with tempfile.NamedTemporaryFile(dir=BOOK.parent,suffix='.xlsx',delete=False) as f:tmp=Path(f.name)
    try:
        for sheet in w:
            for row in sheet.iter_rows():
                for cell in row:
                    if cell.value is not None:
                        font=copy(cell.font); font.sz=14; cell.font=font
                sheet.row_dimensions[row[0].row].height=max(sheet.row_dimensions[row[0].row].height or 0,34)
        w.save(tmp)
        if BOOK.read_bytes()!=raw: raise Conflict('Excel жаңа нұсқаны сақтады. Бетті жаңартыңыз.')
        if BOOK.with_name('~$'+BOOK.name).exists(): raise PermissionError()
        os.replace(tmp,BOOK)
        sync_prices(w)
        sync_python_data(w)
    finally:tmp.unlink(missing_ok=True)

class Handler(BaseHTTPRequestHandler):
    def reply(self,data,mime='application/json',code=200,headers=None):
        blob=data if isinstance(data,bytes) else json.dumps(data,ensure_ascii=False).encode()
        self.send_response(code)
        self.send_header('Content-Type',mime)
        self.send_header('Cache-Control','no-store')
        for name, value in (headers or {}).items(): self.send_header(name, value)
        self.send_header('Content-Length',str(len(blob)))
        self.end_headers()
        self.wfile.write(blob)
    def account(self):
        cookies = {}
        for item in self.headers.get('Cookie', '').split(';'):
            if '=' in item:
                key, value = item.strip().split('=', 1); cookies[key] = value
        session = SESSIONS.get(cookies.get('motordesk_session'))
        if not session or session['expires'] < time.time(): return None
        return session['account']
    def payload(self):
        length=int(self.headers.get('Content-Length',0))
        if not 0<length<30000:raise ValueError('Сұрау көлемі жарамсыз.')
        return json.loads(self.rfile.read(length))
    def do_GET(self):
        try:
            if self.path=='/':return self.reply((ROOT/'index.html').read_bytes(),'text/html; charset=utf-8')
            if self.path in ('/assets/avatar.png', '/assets/garage.jpg', '/assets/service.jpg'):
                image = ROOT / self.path.lstrip('/')
                mime = 'image/png' if image.suffix == '.png' else 'image/jpeg'
                return self.reply(image.read_bytes(), mime)
            account = self.account()
            if not account:return self.reply({'error':'Жүйеге кіріңіз.'},code=401)
            raw=BOOK.read_bytes()
            if self.path=='/Avtoservis.xlsx':
                if account['role']!='admin':return self.reply({'error':'Тек әкімшіге рұқсат.'},code=403)
                return self.reply(raw,'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
            if self.path=='/version':return self.reply(revision(raw))
            if self.path=='/api':return self.reply(state(load_workbook(BytesIO(raw)),revision(raw),account))
            self.send_error(404)
        except Exception as exc:self.reply({'error':str(exc)},code=400)
    def do_POST(self):
        try:
            if self.path=='/login':
                payload=self.payload(); login=str(payload.get('login','')).strip(); password=str(payload.get('password',''))
                user=USERS.get(login)
                if not user or not secrets.compare_digest(user['password'],password):
                    return self.reply({'error':'Логин немесе құпиясөз қате.'},code=401)
                sid=secrets.token_urlsafe(32); account={'login':login,'role':user['role'],'name':user['name']}
                SESSIONS[sid]={'account':account,'expires':time.time()+43200}
                return self.reply({'ok':True,'role':user['role']},headers={'Set-Cookie':f'motordesk_session={sid}; HttpOnly; SameSite=Strict; Path=/; Max-Age=43200'})
            if self.path=='/logout':
                account=self.account()
                for sid, session in list(SESSIONS.items()):
                    if account and session['account']['login']==account['login']:SESSIONS.pop(sid,None)
                return self.reply({'ok':True},headers={'Set-Cookie':'motordesk_session=; HttpOnly; SameSite=Strict; Path=/; Max-Age=0'})
            account=self.account()
            if self.path!='/api' or not account or account['role']!='admin' or self.headers.get('X-Desk-Token')!=TOKEN:
                return self.reply({'error':'Тек әкімші өзгерте алады.'},code=403)
            payload=self.payload()
            with LOCK:update(payload)
            self.reply({'ok':True})
        except PermissionError:self.reply({'error':'Excel файлын жауып, «Excel-ге сақтау» батырмасын қайта басыңыз.'},code=423)
        except Exception as exc:self.reply({'error':str(exc)},code=409 if isinstance(exc,Conflict) else 400)

if __name__=='__main__':
    workbook = load_workbook(BOOK)
    sync_prices(workbook)
    sync_python_data(workbook)
    console_snapshot(workbook)
    threading.Thread(target=watch_book,daemon=True).start()
    render_port = os.environ.get('PORT')
    port = int(render_port or 8765)
    host = '0.0.0.0' if render_port else '127.0.0.1'
    server=ThreadingHTTPServer((host,port),Handler)
    url=f'http://127.0.0.1:{port}'
    print('Motor Desk  |  '+url,flush=True)
    if '--open' in sys.argv:webbrowser.open(url)
    server.serve_forever()
