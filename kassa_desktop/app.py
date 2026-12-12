"""Fast local PROTECTOR Kassa: SQLite first, queued Excel sync."""
from __future__ import annotations
import json, sqlite3, threading, time, sys, math
from datetime import date, datetime, timedelta

from pathlib import Path
from typing import Any
from fastapi import FastAPI, HTTPException
from fastapi.responses import HTMLResponse
from pydantic import BaseModel

HERE=Path(__file__).resolve().parent
ROOT=HERE.parent
sys.path.insert(0,str(ROOT))
DB=HERE/'kassa.db'
CFG=ROOT/'config.json'
PAYMENTS=['Наличные','Карта СБ','По РС']
EXPENSE_CATEGORIES=['Хознужды','Расходники','Аренда','Краска и материалы','Коммуналка','Прочий расход']
SERVICES=['Покраска стандартная','Покраска оригинальная','Алмазная проточка стандартная','Алмазная проточка разноширокая','Пескоструй','Подготовка','Правка','Сварка','Димет','Шиномонтаж','Логотип','Подбор','Прочее']
RATE_DEFAULTS={
 'Покраска стандартная':dict(zip(['R13','R14','R15','R16','R17','R18','R19','R20','R21','R22','МОТО'],[550,600,700,800,1000,1200,1300,1400,1500,1600,1000])),
 'Покраска оригинальная':dict(zip(['R13','R14','R15','R16','R17','R18','R19','R20','R21','R22','МОТО'],[700,800,950,1100,1350,1600,1700,1800,1900,2100,1300])),
 'Алмазная проточка стандартная':dict(zip(['R13','R14','R15','R16','R17','R18','R19','R20','R21','R22'],[900,900,1200,1500,1650,1800,2100,2400,2700,3000])),
 'Алмазная проточка разноширокая':dict(zip(['R13','R14','R15','R16','R17','R18','R19','R20','R21','R22'],[1100,1100,1500,1800,2000,2200,2600,2900,3300,3600])),
 'Пескоструй':dict(zip(['R13','R14','R15','R16','R17','R18','R19','R20','R21','R22','МОТО'],[450,500,600,700,850,950,1000,1100,1200,1300,700])),
 'Подготовка':dict(zip(['R13','R14','R15','R16','R17','R18','R19','R20','R21','R22','МОТО'],[400,450,500,600,700,800,900,1000,1100,1200,700]))}

def cfg_read():
 try:return json.loads(CFG.read_text(encoding='utf-8'))
 except Exception:return {}

def cfg_write(c):
 tmp=CFG.with_suffix('.json.tmp')
 tmp.write_text(json.dumps(c,ensure_ascii=False,indent=2),encoding='utf-8')
 tmp.replace(CFG)

def telegram_config_write(c):
 path=ROOT/'tg_bot'/'telegram_calc_config.json'
 try:
  telegram=json.loads(path.read_text(encoding='utf-8')) if path.exists() else {}
 except (OSError,json.JSONDecodeError):
  telegram={}
 if not isinstance(telegram,dict):telegram={}
 for key in ('admin_ids','manager_ids'):
  if key in c:telegram[key]=c[key]
 path.parent.mkdir(parents=True,exist_ok=True)
 tmp=path.with_suffix('.json.tmp')
 tmp.write_text(json.dumps(telegram,ensure_ascii=False,indent=2)+'\n',encoding='utf-8')
 tmp.replace(path)


def telegram_id_list(value):
 if isinstance(value,str):
  values=value.replace(';',',').replace('\n',',').split(',')
 elif isinstance(value,(list,tuple,set)):
  values=value
 else:
  raise ValueError('список Telegram ID должен быть строкой или массивом')
 result=[]
 for item in values:
  text=str(item).strip()
  if not text:continue
  try:ident=int(text)
  except ValueError:raise ValueError('Telegram ID должен быть числом') from None
  if ident not in result:result.append(ident)
 return result

def excel_path():
 c=cfg_read()
 p=c.get('excel_path') or c.get('excel_file') or 'kassa_desktop/sample_studio.xlsx'
 q=Path(p).expanduser()
 return q if q.is_absolute() else ROOT/q

def excel_payment(value):
 v=(value or '').strip().lower()
 return {'наличные':'наличные','карта сб':'по карте сб','по карте сб':'по карте сб','по рс':'по рс/терминал','по рс/терминал':'по рс/терминал','карта':'по карте сб','сб':'по карте сб','терминал':'по рс/терминал','по сб':'по карте сб'}.get(v,value)

class Connection(sqlite3.Connection):
 def __exit__(self, exc_type, exc, tb):
  try:
   if exc_type is None:self.commit()
   else:self.rollback()
  finally:self.close()
  return False

def dbconn():
 c=sqlite3.connect(DB,timeout=10,factory=Connection);c.row_factory=sqlite3.Row;c.execute('PRAGMA journal_mode=WAL');return c

def initdb():
 with dbconn() as c:
  c.executescript('''CREATE TABLE IF NOT EXISTS orders(id INTEGER PRIMARY KEY, date TEXT, client TEXT, radius TEXT, wheels INTEGER, status TEXT, payment TEXT, paid_date TEXT, total REAL, created TEXT);
  CREATE TABLE IF NOT EXISTS services(id INTEGER PRIMARY KEY, order_id INTEGER, name TEXT, amount REAL, master TEXT, salary REAL, master2 TEXT DEFAULT '', salary2 REAL DEFAULT 0);
  CREATE TABLE IF NOT EXISTS expenses(id INTEGER PRIMARY KEY, date TEXT, category TEXT, comment TEXT, amount REAL, payment TEXT, master TEXT);
  CREATE TABLE IF NOT EXISTS payouts(id INTEGER PRIMARY KEY, date TEXT, master TEXT, amount REAL, period TEXT, expense_id INTEGER DEFAULT NULL);
  CREATE TABLE IF NOT EXISTS sync_queue(id INTEGER PRIMARY KEY, payload TEXT, attempts INTEGER DEFAULT 0, error TEXT DEFAULT '', done INTEGER DEFAULT 0);
  CREATE TABLE IF NOT EXISTS settings(key TEXT PRIMARY KEY,value TEXT);
  CREATE TABLE IF NOT EXISTS avito_alerts(id INTEGER PRIMARY KEY AUTOINCREMENT,created_at TEXT NOT NULL,client_name TEXT NOT NULL DEFAULT '',message_preview TEXT NOT NULL DEFAULT '',chat_url TEXT NOT NULL DEFAULT '',chat_key TEXT NOT NULL DEFAULT '',is_read INTEGER NOT NULL DEFAULT 0);''')
  alert_columns={r['name'] for r in c.execute('PRAGMA table_info(avito_alerts)')}
  for name,definition in [('created_at',"TEXT NOT NULL DEFAULT ''"),('client_name',"TEXT NOT NULL DEFAULT ''"),('message_preview',"TEXT NOT NULL DEFAULT ''"),('chat_url',"TEXT NOT NULL DEFAULT ''"),('chat_key',"TEXT NOT NULL DEFAULT ''"),('is_read','INTEGER NOT NULL DEFAULT 0'),('listing_title',"TEXT DEFAULT ''"),('handover_reason',"TEXT DEFAULT ''")]:
   if name not in alert_columns:c.execute(f'ALTER TABLE avito_alerts ADD COLUMN {name} {definition}')
  payout_columns={r['name'] for r in c.execute('PRAGMA table_info(payouts)')}
  if 'expense_id' not in payout_columns:c.execute('ALTER TABLE payouts ADD COLUMN expense_id INTEGER DEFAULT NULL')
  # Link legacy advances only when both sides have an unambiguous match.
  legacy=c.execute("SELECT p.id,e.id expense_id FROM payouts p JOIN expenses e ON e.date=p.date AND e.master=p.master AND e.amount=p.amount WHERE p.expense_id IS NULL AND p.period!='Выплата' AND e.category='Аванс мастеру' AND NOT EXISTS(SELECT 1 FROM payouts used WHERE used.expense_id=e.id)").fetchall()
  for link in legacy:
   if sum(r['id']==link['id'] for r in legacy)==1 and sum(r['expense_id']==link['expense_id'] for r in legacy)==1:
    c.execute('UPDATE payouts SET expense_id=? WHERE id=?',(link['expense_id'],link['id']))
  service_columns={r['name'] for r in c.execute('PRAGMA table_info(services)')}
  if 'master2' not in service_columns:c.execute("ALTER TABLE services ADD COLUMN master2 TEXT DEFAULT ''")
  if 'salary2' not in service_columns:c.execute('ALTER TABLE services ADD COLUMN salary2 REAL DEFAULT 0')
  if 'excel_salary_exported' not in service_columns:c.execute('ALTER TABLE services ADD COLUMN excel_salary_exported INTEGER NOT NULL DEFAULT 1')
  if not c.execute("SELECT 1 FROM settings WHERE key='rates'").fetchone():c.execute('INSERT INTO settings VALUES(?,?)',('rates',json.dumps(RATE_DEFAULTS)))

initdb()
app=FastAPI(title='PROTECTOR Kassa')

def enqueue(payload, connection=None):
 encoded=json.dumps(payload,ensure_ascii=False,default=lambda value:value.isoformat() if hasattr(value,'isoformat') else str(value))
 if connection is not None:
  connection.execute('INSERT INTO sync_queue(payload) VALUES(?)',(encoded,))
 else:
  with dbconn() as c:c.execute('INSERT INTO sync_queue(payload) VALUES(?)',(encoded,))

def backup_database():
 raw=cfg_read().get('excel',{}).get('backup_dir') or 'backups'
 target=Path(raw).expanduser()
 if not target.is_absolute():target=ROOT/target
 try:
  target.mkdir(parents=True,exist_ok=True)
  backup=target/f'backup_kassa_{date.today().isoformat()}.db'
  if not backup.exists() and DB.exists():
   with sqlite3.connect(DB) as source,sqlite3.connect(backup) as destination:source.backup(destination)
  backups=sorted(target.glob('backup_kassa_????-??-??.db'),key=lambda p:p.name,reverse=True)
  for old in backups[14:]:old.unlink(missing_ok=True)
 except Exception as e: print(f'Kassa backup failed: {e}',file=sys.stderr)

def worker():
 while True:
  try:
   with dbconn() as c: row=c.execute('SELECT * FROM sync_queue WHERE done=0 ORDER BY id LIMIT 1').fetchone()
   if row:
    try:
     from kassa_desktop.excel_sync import ExcelBook
     backup_database();book=ExcelBook(excel_path()); payload=json.loads(row['payload']); payload['date']=date.fromisoformat(payload['date'][:10]) if isinstance(payload.get('date'),str) else payload.get('date'); book.append(payload)
     with dbconn() as c:c.execute('UPDATE sync_queue SET done=1,error="" WHERE id=?',(row['id'],))
    except Exception as e:
     with dbconn() as c:c.execute('UPDATE sync_queue SET attempts=attempts+1,error=? WHERE id=?',(str(e)[:500],row['id']))
     time.sleep(min(60,2+row['attempts']*3))
   else:time.sleep(1)
  except Exception:time.sleep(2)

threading.Thread(target=worker,name='excel-sync',daemon=True).start()

class OrderIn(BaseModel):date:str;client:str;radius:str;wheels:int=4;status:str;payment:str|None=None;services:list[dict[str,Any]]
class ExpenseIn(BaseModel):category:str;comment:str='';amount:float;date:str|None=None;payment:str='Наличные';master:str|None=None
class PayIn(BaseModel):payment:str;amount:float|None=None
class ChatIn(BaseModel):messages:list[dict[str,str]]

@app.get('/',response_class=HTMLResponse)
def home():return HTML

@app.get('/api/bootstrap')
def bootstrap():
 c=cfg_read()
 cat=c.get('catalog',{})
 rates=c.get('rates')
 if not rates:
  try:
   with dbconn() as db:
    row=db.execute("SELECT value FROM settings WHERE key='rates'").fetchone()
    if row:rates=json.loads(row[0])
  except Exception:rates=None
 if not rates:rates=RATE_DEFAULTS

 masters=c.get('masters') or [x['name'] for x in cat.get('employees',[]) if x.get('active',True)] or ['Сергей Ф','Леха','Геннадий П','Рома П','Денис М','Максим М','Сергей Т','Дима Ш']
 expense_categories=c.get('expense_categories',EXPENSE_CATEGORIES)
 aeza=c.get('aeza_ssh') if isinstance(c.get('aeza_ssh'),dict) else {}
 from bot_brain import get_llm_credentials
 _,_,model=get_llm_credentials(c)

 with dbconn() as db:
  orders=[dict(x) for x in db.execute('SELECT * FROM orders ORDER BY id DESC')]
  services=[dict(x) for x in db.execute('SELECT * FROM services ORDER BY id')]
  expenses=[dict(x) for x in db.execute('SELECT * FROM expenses ORDER BY id DESC')]
  payouts=[dict(x) for x in db.execute('SELECT * FROM payouts ORDER BY id DESC')]
  sync=dict(db.execute('SELECT count(*) n,sum(done=0) pending FROM sync_queue').fetchone())

 return {
  'services_catalog':SERVICES,
  'employees':masters,
  'masters':masters,
  'expense_categories':expense_categories,
  'payments':PAYMENTS,
  'rates':rates,
  'orders':orders,
  'services':services,
  'expenses':expenses,
  'payouts':payouts,
  'sync':sync,
  'excel_path':str(excel_path()),
  'neurozal_model':model,
  'neuro_model':model,
  'model':model,
  'admin_ids':c.get('admin_ids',[]),
  'manager_ids':c.get('manager_ids',[]),
  'aeza_host':aeza.get('host','45.80.228.133'),
  'aeza_user':aeza.get('username',''),
  'aeza_key_path':aeza.get('key_path','')
 }

@app.post('/api/orders')
def create_order(data:OrderIn):
 if not data.client.strip() or not data.services:raise HTTPException(400,'Укажите клиента и минимум одну работу')
 if data.status not in ('Оплачено сразу','Готово, ожидает выдачи и оплаты'):raise HTTPException(400,'Неизвестный статус')
 for s in data.services:
  if (s.get('master2') or '').strip() and not (s.get('master') or '').strip():raise HTTPException(400,'Укажите первого мастера')
  if any(not math.isfinite(float(s.get(k) or 0)) for k in ('amount','salary')):raise HTTPException(400,'Некорректная сумма')
 if data.status=='Оплачено сразу' and data.payment not in PAYMENTS:raise HTTPException(400,'Выберите способ оплаты')
 total=sum(max(0,float(s.get('amount') or 0)) for s in data.services)
 with dbconn() as c:
  cur=c.execute('INSERT INTO orders(date,client,radius,wheels,status,payment,paid_date,total,created) VALUES(?,?,?,?,?,?,?,?,?)',(data.date,data.client,data.radius,data.wheels,data.status,data.payment if data.status=='Оплачено сразу' else None,data.date if data.status=='Оплачено сразу' else None,total,datetime.now().isoformat(timespec='seconds')));oid=cur.lastrowid
  for s in data.services:
   amount=max(0,float(s.get('amount') or 0));master=(s.get('master') or '').strip();master2=(s.get('master2') or '').strip();salary=max(0,float(s.get('salary') or 0));salary1=salary/2 if master2 and master2!=master else salary;salary2=salary/2 if master2 and master2!=master else 0;name=str(s.get('name') or 'Работа')
   paid=data.status=='Оплачено сразу'
   c.execute('INSERT INTO services(order_id,name,amount,master,salary,master2,salary2,excel_salary_exported) VALUES(?,?,?,?,?,?,?,?)',(oid,name,amount,master,salary1,master2 if salary2 else '',salary2,int(paid)))
   if paid:enqueue({'date':date.fromisoformat(data.date),'category':name,'desc':f'Заказ #{oid} · {data.client} · {data.radius} · {data.wheels} шт.','payment':excel_payment(data.payment),'amount':amount,'salaries':({master:salary1} if master and salary1 else {})|({master2:salary2} if master2 and master2!=master and salary2 else {})},c)
 return {'id':oid,'total':total}

def operation_date(value):
 try:return date.fromisoformat(value) if value else date.today()
 except ValueError:raise HTTPException(400,'Некорректная дата')

@app.post('/api/update')
def update_from_github():
 try:
  from project_updater import update_project
  return update_project()
 except Exception as e:raise HTTPException(500,f'Не удалось обновить: {e}')

@app.post('/api/expenses')
def add_expense(d:ExpenseIn):
 if not math.isfinite(d.amount) or d.amount<=0:raise HTTPException(400,'Сумма должна быть больше нуля')
 expense_date=operation_date(d.date)
 with dbconn() as c:
  c.execute('INSERT INTO expenses(date,category,comment,amount,payment,master) VALUES(?,?,?,?,?,?)',(expense_date.isoformat(),d.category,d.comment,d.amount,d.payment,d.master))
  enqueue({'date':expense_date,'category':d.category,'desc':(d.master+' · ' if d.master else '')+d.comment,'payment':'Расход ('+excel_payment(d.payment)+')','amount':d.amount,'salaries':{}},c)
 return {'ok':True}

@app.post('/api/payouts')
def payout(d:ExpenseIn):
 if not math.isfinite(d.amount) or d.amount<=0 or not d.master or not d.master.strip():raise HTTPException(400,'Укажите мастера и сумму')
 advance_date=operation_date(d.date)
 with dbconn() as c:
  expense=c.execute('INSERT INTO expenses(date,category,comment,amount,payment,master) VALUES(?,?,?,?,?,?)',(advance_date.isoformat(),'Аванс мастеру',d.comment,d.amount,d.payment,d.master))
  c.execute('INSERT INTO payouts(date,master,amount,period,expense_id) VALUES(?,?,?,?,?)',(advance_date.isoformat(),d.master,d.amount,advance_date.isoformat()[:7],expense.lastrowid))
  enqueue({'date':advance_date,'category':'Аванс мастеру','desc':d.master+' · '+d.comment,'payment':'Расход ('+excel_payment(d.payment)+')','amount':d.amount,'salaries':{}},c)
 return {'ok':True}

@app.post('/api/payouts/close')
def close_payout(d:ExpenseIn):
 if not d.master or not d.master.strip() or not math.isfinite(d.amount) or d.amount<=0:raise HTTPException(400,'Нет суммы к выплате')
 with dbconn() as c:
  c.execute('BEGIN IMMEDIATE')
  earned=c.execute('SELECT COALESCE(SUM(CASE WHEN master=? THEN salary ELSE 0 END + CASE WHEN master2=? THEN salary2 ELSE 0 END),0) FROM services',(d.master,d.master)).fetchone()[0]
  issued=c.execute('SELECT COALESCE(SUM(amount),0) FROM payouts WHERE master=?',(d.master,)).fetchone()[0]
  balance=round(earned-issued,2)
  if round(d.amount,2)>balance or balance<=0:raise HTTPException(409,f'Остаток к выплате: {balance:.2f} ₽. Обновите ведомость')
  payout_date=date.today().isoformat();description=f'Выплата ЗП: {d.master} (за период)'
  expense=c.execute('INSERT INTO expenses(date,category,comment,amount,payment,master) VALUES(?,?,?,?,?,?)',(payout_date,'Выплата ЗП',description,d.amount,'Наличные',d.master))
  expense_id=expense.lastrowid
  c.execute('INSERT INTO payouts(date,master,amount,period,expense_id) VALUES(?,?,?,?,?)',(payout_date,d.master,d.amount,'Выплата',expense_id))
  enqueue({'date':date.today(),'category':'Выплата ЗП','desc':description,'payment':'Расход (наличные)','amount':d.amount,'salaries':{}},c)
 return {'ok':True}

@app.delete('/api/operations/{kind}/{ident}')
def delete_op(kind:str,ident:int):
 table={'expense':'expenses','order':'orders'}.get(kind)
 if not table:raise HTTPException(400,'Нельзя удалить этот тип записи')
 with dbconn() as c:
  if kind=='order':c.execute('DELETE FROM services WHERE order_id=?',(ident,))
  if kind=='expense':c.execute('DELETE FROM payouts WHERE expense_id=?',(ident,))
  c.execute(f'DELETE FROM {table} WHERE id=?',(ident,))
 return {'ok':True}

@app.post('/api/settings')
@app.put('/api/settings')
def settings(d:dict):
 c=cfg_read()
 if 'excel_path' in d:
  ep=str(d['excel_path']).strip()
  c['excel_path']=ep
  c['excel_file']=ep
 key=str(d.get('neurozal_api_key') or d.get('api_key') or d.get('neuro_api_key') or '').strip()
 if key:
  c['neurozal_api_key']=key
  c['neuro_api_key']=key
  c['api_key']=key
  if isinstance(c.get('ai'),dict) and isinstance(c['ai'].get('providers'),dict) and isinstance(c['ai']['providers'].get('neurozal'),dict):
   c['ai']['providers']['neurozal']['api_key']=key
 m=str(d.get('neurozal_model') or d.get('model') or d.get('neuro_model') or '').strip()
 if m:
  c['neurozal_model']=m
  c['neuro_model']=m
  c['model']=m
  if isinstance(c.get('ai'),dict) and isinstance(c['ai'].get('providers'),dict) and isinstance(c['ai']['providers'].get('neurozal'),dict):
   c['ai']['providers']['neurozal']['model']=m
 if 'expense_categories' in d:
  c['expense_categories']=[str(n).strip() for n in d['expense_categories'] if str(n).strip()]
 if 'employees' in d or 'masters' in d:
  raw_masters=d.get('masters') if 'masters' in d else d.get('employees',[])
  masters_list=[str(n).strip() for n in raw_masters if str(n).strip()]
  c['masters']=masters_list
  c['catalog']=c.get('catalog',{})
  c['catalog']['employees']=[{'name':n,'active':True,'zp_method':'none','zp_value':0} for n in masters_list]
 if 'rates' in d:
  c['rates']=d['rates']
  with dbconn() as db:
   db.execute("UPDATE settings SET value=? WHERE key='rates'",(json.dumps(d['rates'],ensure_ascii=False),))
 telegram_changed=False
 for key in ('admin_ids','manager_ids'):
  if key in d:
   try:
    c[key]=telegram_id_list(d[key])
   except ValueError as exc:
    raise HTTPException(400,str(exc)) from exc
   telegram_changed=True
 if 'aeza_ssh' in d:
  if not isinstance(d['aeza_ssh'],dict):raise HTTPException(400,'Настройки SSH должны быть объектом')
  current=c.get('aeza_ssh') if isinstance(c.get('aeza_ssh'),dict) else {}
  current.update({key:str(value).strip() for key,value in d['aeza_ssh'].items() if key in ('host','username','key_path')})
  c['aeza_ssh']=current
 cfg_write(c)
 if telegram_changed:telegram_config_write(c)
 return {'ok':True}

@app.put('/api/expense-categories')
def update_expense_categories(d:dict):
 categories=list(dict.fromkeys(str(x).strip() for x in d.get('categories',[]) if str(x).strip()))
 c=cfg_read()
 c['expense_categories']=categories
 cfg_write(c)
 return {'expense_categories':categories}

@app.get('/api/avito-alerts')
def avito_alerts():
 with dbconn() as c:return [dict(r) for r in c.execute('SELECT * FROM avito_alerts WHERE is_read=0 ORDER BY id DESC LIMIT 30')]

@app.get('/api/avito-alerts/all')
def avito_alerts_all():
  with dbconn() as c:return [dict(r) for r in c.execute('SELECT * FROM avito_alerts ORDER BY id DESC')]

@app.post('/api/avito-alerts/{alert_id}/read')
def mark_avito_alert_read(alert_id:int):
 with dbconn() as c:c.execute('UPDATE avito_alerts SET is_read=1 WHERE id=?',(alert_id,))
 return {'ok':True}

@app.post('/api/orders/{oid}/pay')
def pay_order(oid:int,data:PayIn):
 if data.payment not in PAYMENTS:raise HTTPException(400,'Выберите способ оплаты')
 with dbconn() as c:
  c.execute('BEGIN IMMEDIATE')
  o=c.execute('SELECT * FROM orders WHERE id=?',(oid,)).fetchone()
  if not o:raise HTTPException(404,'Заказ не найден')
  if o['status']!='Готово, ожидает выдачи и оплаты':raise HTTPException(409,'Заказ уже оплачен')
  amount=float(data.amount if data.amount is not None else o['total'] or 0)
  if not math.isfinite(amount) or amount<0:raise HTTPException(400,'Некорректная сумма оплаты')
  c.execute("UPDATE orders SET status='Оплачено сразу',payment=?,paid_date=?,total=? WHERE id=?",(data.payment,date.today().isoformat(),amount,oid))
  sv=c.execute('SELECT * FROM services WHERE order_id=?',(oid,)).fetchall()
  original=sum(float(s['amount'] or 0) for s in sv)
  for s in sv:
   paid_amount=amount*(float(s['amount'] or 0)/original) if original else 0
   salaries={}
   if not s['excel_salary_exported']:
    if s['master'] and s['salary']:salaries[s['master']]=s['salary']
    if s['master2'] and s['salary2']:salaries[s['master2']]=s['salary2']
   enqueue({'date':date.today(),'category':s['name'],'desc':f'Оплата заказа #{oid} · {o["client"]}','payment':excel_payment(data.payment),'amount':paid_amount,'salaries':salaries},c)
   c.execute('UPDATE services SET excel_salary_exported=1 WHERE id=?',(s['id'],))
 return {'ok':True}

@app.post('/api/avito')
def avito(d:ChatIn):
 from bot_brain import ask_brain, NeuroZalError
 try:
  reply=ask_brain(d.messages,cfg_read(),raise_errors=True)
  if not reply or not str(reply).strip():
   raise HTTPException(502,'NeuroZal: нет пригодного ответа клиенту')
  return {'reply':reply}
 except NeuroZalError as e:raise HTTPException(e.status_code,e.response_text) from e
 except HTTPException:raise
 except Exception as e:raise HTTPException(500,f'Avito: {e}')

HTML='''<!doctype html><html lang="ru"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>PROTECTOR · Касса</title><style>
:root{--bg:#f3f5f4;--ink:#18221e;--muted:#76817c;--green:#166b50;--lime:#d9f276;--line:#e4e9e6;--card:#fff;--red:#bd4e3a}*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--ink);font:15px/1.45 Inter,"Segoe UI",sans-serif}button,input,select,textarea{font:inherit}button{border:0;border-radius:12px;background:var(--green);color:white;padding:12px 16px;min-height:44px;font-weight:650;cursor:pointer}button:hover{filter:brightness(1.08)}button.secondary{background:#e8efeb;color:var(--ink)}button.danger{background:#fff0ed;color:var(--red)}.shell{display:grid;grid-template-columns:248px 1fr;min-height:100vh}.side{background:#12241d;color:#ecf3ef;padding:26px 16px;display:flex;flex-direction:column;gap:8px}.brand{padding:5px 13px 25px;font-size:18px;font-weight:800;letter-spacing:.04em}.brand small{display:block;color:#91a69a;font-size:11px;margin-top:4px}.nav{background:transparent;text-align:left;color:#b7c7be;width:100%;border-radius:10px}.nav.active,.nav:hover{background:#264236;color:white}.sidefoot{margin-top:auto;color:#8ba094;font-size:12px;padding:12px}.main{padding:32px clamp(18px,4vw,54px);max-width:1600px;width:100%;margin:auto}.top{display:flex;align-items:center;justify-content:space-between;margin-bottom:26px}.eyebrow{color:var(--green);font-size:12px;font-weight:800;letter-spacing:.1em;text-transform:uppercase}.top h1{font-size:clamp(26px,3vw,38px);letter-spacing:-.04em;margin:5px 0}.pill{border-radius:50px;background:#e4eee9;color:var(--green);padding:9px 13px;font-size:12px}.grid{display:grid;grid-template-columns:repeat(12,1fr);gap:16px}.card{background:var(--card);border:1px solid var(--line);border-radius:18px;padding:22px;box-shadow:0 5px 22px #1b35250a}.span12{grid-column:span 12}.span8{grid-column:span 8}.span6{grid-column:span 6}.span4{grid-column:span 4}.section-title{display:flex;align-items:center;justify-content:space-between;margin:0 0 17px}.section-title h2{font-size:19px;letter-spacing:-.025em;margin:0}.sub{color:var(--muted);font-size:13px}.formgrid{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:12px}.field{display:flex;flex-direction:column;gap:6px}.field label{font-size:12px;color:var(--muted);font-weight:600}.field input,.field select,.field textarea{border:1px solid var(--line);border-radius:10px;padding:10px 12px;background:white;color:var(--ink);width:100%}.field input:focus,.field select:focus,.field textarea:focus{border-color:var(--green);outline:none;box-shadow:0 0 0 3px #166b5015}.service-head{display:grid;grid-template-columns:2.5fr 1fr 1.3fr 1.3fr 1fr 1fr 40px;gap:8px;font-size:12px;color:var(--muted);font-weight:700;margin-bottom:6px}.service-row{display:grid;grid-template-columns:2.5fr 1fr 1.3fr 1.3fr 1fr 1fr 40px;gap:8px;align-items:center;margin-bottom:8px}.service-row input,.service-row select{border:1px solid var(--line);border-radius:10px;padding:9px 11px;background:white}.service-row .calc{font-size:12px;color:var(--muted);text-align:center}.totalbar{display:flex;justify-content:space-between;align-items:center;padding:16px 20px;border-radius:14px;background:#f0f5f2;margin:16px 0;font-size:16px}.totalbar strong{font-size:22px;color:var(--green)}.actions{display:flex;gap:12px;align-items:center}.tablewrap{overflow:auto;margin-top:12px}table{width:100%;border-collapse:collapse;font-size:13px}th,td{padding:10px 12px;text-align:left;border-bottom:1px solid var(--line)}th{color:var(--muted);font-size:12px;font-weight:700}tr:hover td{background:#fafcfb}.tag{display:inline-block;padding:3px 9px;border-radius:20px;font-size:11px;font-weight:700;background:#eef4f0;color:var(--green)}.rates input{width:68px;padding:6px;border-radius:8px;border:1px solid var(--line);text-align:center}.chat{height:360px;overflow-y:auto;border:1px solid var(--line);border-radius:14px;padding:14px;background:#fafcfb;display:flex;flex-direction:column;gap:10px}.bubble{max-width:80%;padding:10px 14px;border-radius:14px;font-size:14px;background:#f0f3f1;align-self:flex-start}.bubble.me{background:#166b50;color:white;align-self:flex-end}.bubble.typing{color:var(--muted);font-style:italic}.hidden{display:none!important}.category-list{display:flex;flex-wrap:wrap;gap:8px;margin-top:10px}.category-item{display:inline-flex;align-items:center;gap:6px;background:#f0f5f2;border:1px solid var(--line);border-radius:20px;padding:4px 10px;font-size:13px}.category-item button{background:transparent;color:var(--red);padding:0;min-height:auto;font-size:16px;cursor:pointer}.inline{display:flex;gap:8px;align-items:center}.toast{position:fixed;bottom:24px;right:24px;background:#18221e;color:white;padding:12px 20px;border-radius:12px;font-size:14px;z-index:99;box-shadow:0 8px 30px #00000030}
@media(max-width:950px){.shell{grid-template-columns:1fr}.side{position:sticky;top:0;z-index:3;flex-direction:row;overflow:auto;padding:9px;background:#12241d}.brand{display:none}.nav{white-space:nowrap;width:auto;padding:10px 12px;min-height:42px}.sidefoot{display:none}.main{padding:23px 18px}.metriccard{grid-column:span 6}.span8,.span6,.span4{grid-column:span 12}}@media(max-width:620px){.main{padding:19px 13px}.top{align-items:flex-start}.top .pill{display:none}.formgrid{grid-template-columns:repeat(2,minmax(0,1fr))}.service-row{grid-template-columns:repeat(2,minmax(0,1fr)) 40px}.service-row .svc{grid-column:span 2}.service-row .amount,.service-row .service-master,.service-row .service-master2,.service-row .salary,.service-row .calc{grid-column:span 1}.service-head{display:none}.metriccard{grid-column:span 6}.card{padding:16px}.hide-mobile{display:none}}
@media print{@page{size:A4;margin:15mm}body{background:#fff;color:#000;font:11pt/1.35 Arial,sans-serif}.side,.top,.page:not(#page-payroll),#page-payroll>article>.section-title,.print-control,.payroll-action,#payroll-table{display:none!important}#page-payroll{display:block!important}.shell,.main{display:block!important;max-width:none!important;width:auto!important;margin:0!important;padding:0!important}.card{border:0!important;box-shadow:none!important;padding:0!important}#print-area{display:block!important}.pay-slip{page-break-after:always;break-after:page}.pay-slip:last-child{page-break-after:auto;break-after:auto}.pay-slip h1{font-size:20pt;text-align:center;margin:0 0 14pt}.pay-slip h2{font-size:13pt;margin:16pt 0 6pt}.pay-slip table{width:100%;border-collapse:collapse;margin:6pt 0 14pt}.pay-slip th,.pay-slip td{border:1px solid #777;padding:5pt;text-align:left}.pay-slip th{background:#eee!important;-webkit-print-color-adjust:exact;print-color-adjust:exact}.net-pay{font-size:14pt;font-weight:bold;border-top:2px solid #000;padding-top:9pt;margin-top:18pt}.signature{margin-top:35pt;white-space:nowrap}}#print-area{display:none}.avito-alert{position:sticky;top:8px;z-index:20;background:#ffedb3;border:2px solid #f3a712;border-radius:16px;padding:16px 20px;margin:-12px 0 22px;box-shadow:0 8px 28px #69460030;display:flex;align-items:center;justify-content:space-between;gap:16px}.avito-alert.hidden{display:none}.alert-actions{display:flex;gap:10px;align-items:center}.button-link{display:inline-flex;align-items:center;min-height:44px;padding:10px 14px;border-radius:12px;background:#7b4900;color:white;text-decoration:none;font-weight:700}
</style></head><body><div class="shell"><aside class="side"><div class="brand">PROTECTOR<small>КАССА · ЛОКАЛЬНЫЙ УЧЁТ</small></div><button class="nav active" data-page="new">Новый заказ-наряд</button><button class="nav" data-page="waiting">Ожидают оплаты</button><button class="nav" data-page="expenses">Расходы и авансы</button><button class="nav" data-page="payroll">Ведомость ЗП</button><button class="nav" data-page="journal">Журнал операций</button><button class="nav" data-page="avito">Песочница Авито</button><button class="nav" data-page="refs">Справочники</button><div class="sidefoot">Сохраняем в SQLite мгновенно<br>Excel синхронизируется в фоне</div></aside><main class="main"><header class="top"><div><div class="eyebrow">PROTECTOR · WORKSPACE</div><h1 id="title">Новый заказ-наряд</h1><div class="sub" id="subtitle">Оформление работ и начислений мастеров</div></div><div class="pill" id="sync">● Локальная база готова</div></header><div id="avito-alert-banner" class="avito-alert hidden" role="alert"><div><b id="alert-client"></b><div id="alert-preview"></div></div><div class="alert-actions"><a id="alert-chat" target="_blank" rel="noopener" class="button-link">Открыть чат Авито</a><button class="secondary" onclick="closeAvitoAlert()">Принято / Закрыть</button></div></div><section id="page-new" class="page"><div class="grid"><article class="card span12"><div class="section-title"><h2>Данные клиента и автомобиля</h2><span class="tag">Заказ</span></div><div class="formgrid"><div class="field"><label>Дата</label><input id="o-date" type="date" autocomplete="off"></div><div class="field" style="grid-column:span 2"><label>Клиент / автомобиль</label><input id="o-client" placeholder="Ильин Михаил Александрович BMW X5" autocomplete="off"></div><div class="field"><label>Радиус</label><select id="o-radius"></select></div><div class="field"><label>Диски</label><select id="o-wheels"><option>4</option><option>3</option><option>2</option><option>1</option></select></div><div class="field" style="grid-column:span 3"><label>Статус</label><select id="o-status"><option>Оплачено сразу</option><option>Готово, ожидает выдачи и оплаты</option></select></div><div class="field" id="payment-field"><label>Способ оплаты</label><select id="o-payment"></select></div></div></article><article class="card span12"><div class="section-title"><h2>Работы в заказе</h2><button class="secondary" onclick="addService()">＋ Добавить работу</button></div><div class="service-row service-head"><span>Услуга</span><span>Приход, ₽</span><span>Мастер</span><span>Мастер 2</span><span>ЗП, ₽</span><span>Расчёт</span><span></span></div><div class="services" id="service-list"></div><div class="totalbar"><span>Итого по заказу</span><strong id="order-total">0 ₽</strong></div><div class="actions"><button onclick="saveOrder()">Сохранить заказ</button><span class="sub">Запись в кассу не зависит от доступности Excel</span></div></article></div></section><section id="page-waiting" class="page hidden"><article class="card"><div class="section-title"><h2>Готово к выдаче</h2><input id="waiting-search" placeholder="Поиск по клиенту / авто" oninput="renderWaiting()" aria-label="Поиск по клиенту и автомобилю" autocomplete="off"><span class="tag" id="wait-count">0 заказов</span></div><div class="tablewrap" id="waiting-table"></div></article></section><section id="page-expenses" class="page hidden"><div class="grid"><article class="card span6"><div class="section-title"><h2>Новый расход</h2></div><div class="formgrid"><div class="field"><label>Дата</label><input id="e-date" type="date" autocomplete="off"></div><div class="field"><label>Категория</label><select id="e-cat"></select></div><div class="field"><label>Оплата</label><select id="e-pay"></select></div><div class="field"><label>Сумма, ₽</label><input id="e-amount" type="number" min="1" autocomplete="off"></div><div class="field"><label>Пояснение</label><input id="e-comment" autocomplete="off"></div></div><p><button onclick="saveExpense()">Записать расход</button></p></article><article class="card span6"><div class="section-title"><h2>Аванс мастеру</h2></div><div class="formgrid"><div class="field"><label>Мастер</label><select id="a-master"></select></div><div class="field"><label>Дата</label><input id="a-date" type="date" autocomplete="off"></div><div class="field"><label>Сумма, ₽</label><input id="a-amount" type="number" min="1" autocomplete="off"></div><div class="field"><label>Оплата</label><select id="a-pay"></select></div><div class="field"><label>Комментарий</label><input id="a-comment" autocomplete="off"></div></div><p><button onclick="saveAdvance()">Выдать аванс</button></p></article><article class="card span12"><div class="section-title"><h2>Расходы и авансы</h2></div><div class="tablewrap" id="expenses-table"></div></article></div></section><section id="page-payroll" class="page hidden"><article class="card"><div class="section-title"><h2>Начисления и выплаты мастеров</h2><button class="secondary print-control" onclick="printPayroll()">🖨 Распечатать ведомость</button><select id="period" onchange="renderPayroll()"><option value="all" selected>Все невыплаченные начисления</option><option value="month">Текущий месяц</option><option value="prev">Прошлый месяц</option></select><div style="margin-top:10px;display:flex;gap:12px;align-items:center"><label for="payroll-from" style="color:var(--muted);font-size:12px">От:</label><input id="payroll-from" type="date" autocomplete="off" style="flex:0"><label for="payroll-to" style="color:var(--muted);font-size:12px">По:</label><input id="payroll-to" type="date" autocomplete="off" style="flex:0"><button class="secondary" onclick="clearPayrollDates()" style="font-size:12px">Сбросить</button></div></div><div class="tablewrap" id="payroll-table"></div><h3 style="margin:22px 0 10px">История выплат ЗП за период</h3><div class="tablewrap" id="payout-history-table"></div></article></section><section id="page-journal" class="page hidden"><div class="grid"><div class="card metriccard"><div class="metric" id="m-income">0 ₽</div><div class="metriclabel">Приход</div></div><div class="card metriccard"><div class="metric" id="m-expense">0 ₽</div><div class="metriclabel">Расход</div></div><div class="card metriccard"><div class="metric" id="m-debt">0 ₽</div><div class="metriclabel">Ожидает оплаты</div></div><div class="card metriccard"><div class="metric" id="m-profit">0 ₽</div><div class="metriclabel">Чистая прибыль до выплат</div></div><article class="card span12"><div class="section-title"><h2>Операции</h2><button class="secondary" onclick="refresh()">Обновить</button><div style="margin-left:auto;display:flex;gap:12px;align-items:center"><label for="journal-from" style="color:var(--muted);font-size:12px">От:</label><input id="journal-from" type="date" autocomplete="off" style="flex:0"><label for="journal-to" style="color:var(--muted);font-size:12px">По:</label><input id="journal-to" type="date" autocomplete="off" style="flex:0"><button class="secondary" onclick="clearJournalDates()" style="font-size:12px">Сбросить</button></div></div><div id="payment-balances" class="sub"></div><input id="journal-search" placeholder="Поиск по клиенту / авто" oninput="renderJournal()" aria-label="Поиск в журнале по клиенту или автомобилю" autocomplete="off"><div class="tablewrap" id="journal-table"></div></article></div></section><section id="page-avito" class="page hidden"><article class="card"><div class="section-title"><h2>Песочница Авито</h2><span class="sub">Ответ генерирует функция рабочего бота</span></div><div class="chat" id="chat"></div><div class="actions" style="margin-top:12px"><input id="chat-input" style="flex:1;min-width:180px;padding:12px;border:1px solid var(--line);border-radius:10px" placeholder="Напишите сообщение клиенту" onkeydown="if(event.key==='Enter'){event.preventDefault();sendChat()}" autocomplete="off"><button id="chat-send" onclick="sendChat()">Отправить</button></div></article></section><section id="page-refs" class="page hidden"><div class="grid"><article class="card span6"><div class="section-title"><h2>Команда</h2></div><div class="field"><label>Мастера — по одному в строке</label><textarea id="ref-employees" rows="8" autocomplete="off"></textarea></div><p class="sub">Используются в работах, авансах и ведомости.</p></article><article class="card span6"><div class="section-title"><h2>Категории расходов</h2></div><div class="inline"><input id="ref-new-category" placeholder="Новая категория" autocomplete="off"><button type="button" class="secondary" onclick="addExpenseCategory()">Добавить</button></div><div id="expense-categories-list" class="category-list"></div><p class="sub">Категории появятся в списке при оформлении нового расхода.</p></article><article class="card span6"><div class="section-title"><h2>Интеграции</h2></div><div class="field"><label>Путь к рабочему Excel на Яндекс Диске</label><input id="ref-excel" autocomplete="off"></div><div class="formgrid" style="margin-top:12px"><div class="field"><label>Модель NeuroZal</label><input id="ref-model" autocomplete="off"></div><div class="field"><label>API ключ NeuroZal</label><input id="ref-key" type="text" autocomplete="off"></div></div><div class="field" style="margin-top:12px"><label for="ref-telegram-ids">Telegram ID сотрудников (владелец, менеджер — через запятую)</label><input id="ref-telegram-ids" placeholder="123456789, 987654321" aria-describedby="ref-telegram-help" autocomplete="off"><span id="ref-telegram-help" class="sub">Первый ID — владелец, остальные — менеджеры.</span></div><p><button onclick="saveRefs()">Сохранить справочники</button></p><p><button id="update-project" class="secondary" onclick="updateProject()">🔄 Обновить с GitHub</button></p><p id="update-status" class="sub" role="status"></p></article><article class="card span12"><div class="section-title"><h2>Сдельные ставки ЗП за комплект из 4 дисков</h2></div><div class="tablewrap rates" id="rates-table"></div><p class="sub">Для работ с процентным расчётом (правка, сварка, димет, шиномонтаж) начисляется 35% от суммы услуги.</p></article></div></section></main></div><div id="print-area"></div><div id="toast" class="toast hidden"></div>
<script>
async function updateProject(){if(!confirm('Скачать main с GitHub и обновить файлы? После обновления потребуется перезапуск.'))return;const b=document.querySelector('#update-project'),s=document.querySelector('#update-status');b.disabled=true;s.textContent='Скачиваем обновление…';try{const r=await api('/api/update',{method:'POST'});s.textContent=r.message+' Обновлено файлов: '+r.files}catch(e){s.textContent=e.message}finally{b.disabled=false}}let state={},messages=[];const money=n=>new Intl.NumberFormat('ru-RU',{maximumFractionDigits:0}).format(n||0)+' ₽';const esc=x=>String(x??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));async function api(url,opts={}){let r=await fetch(url,{headers:{'Content-Type':'application/json'},...opts});let j=await r.json();if(!r.ok){let d=j.detail;throw Error('HTTP '+r.status+': '+(Array.isArray(d)?d.map(x=>x.msg||String(x)).join(', '):(typeof d==='string'?d:'Ошибка запроса')))}return j}function toast(m){let t=document.querySelector('#toast');t.textContent=m;t.classList.remove('hidden');setTimeout(()=>t.classList.add('hidden'),2600)}let activeAlert=null,seenAlertIds=new Set();async function pollAvitoAlerts(){if(activeAlert)return;try{let alerts=await api('/api/avito-alerts');let alert=alerts.find(x=>!seenAlertIds.has(x.id));if(!alert)return;seenAlertIds.add(alert.id);activeAlert=alert;document.querySelector('#alert-client').textContent=alert.client_name||'Клиент Авито';document.querySelector('#alert-preview').textContent=alert.message_preview||'Нужно ответить клиенту';let link=document.querySelector('#alert-chat');link.href=alert.chat_url||'https://www.avito.ru/profile/messenger';document.querySelector('#avito-alert-banner').classList.remove('hidden');try{let C=window.AudioContext||window.webkitAudioContext;if(C){let c=new C(),o=c.createOscillator(),g=c.createGain();o.connect(g);g.connect(c.destination);o.frequency.value=880;g.gain.setValueAtTime(.16,c.currentTime);g.gain.exponentialRampToValueAtTime(.001,c.currentTime+.45);o.start();o.stop(c.currentTime+.45)}}catch(_){}}catch(e){console.warn('Avito alerts:',e)}}async function closeAvitoAlert(){if(!activeAlert)return;try{await api('/api/avito-alerts/'+activeAlert.id+'/read',{method:'POST'});document.querySelector('#avito-alert-banner').classList.add('hidden');activeAlert=null;pollAvitoAlerts()}catch(e){toast(e.message)}}setInterval(pollAvitoAlerts,5000);pollAvitoAlerts();
const pages={new:['Новый заказ-наряд','Оформление работ и начислений мастеров'],waiting:['Ожидают оплаты','Выполненные работы · долг клиентов'],expenses:['Расходы и авансы','Кассовые расходы и взаиморасчёты'],payroll:['Ведомость ЗП мастеров','Начислено за выполненные работы за вычетом авансов'],journal:['Журнал операций','Обзор кассовых операций'],avito:['Песочница Авито','Проверка ответа рабочего бота'],refs:['Справочники','Мастера, Excel и сдельные ставки']};document.querySelectorAll('.nav').forEach(b=>b.onclick=()=>{document.querySelectorAll('.nav').forEach(x=>x.classList.remove('active'));b.classList.add('active');document.querySelectorAll('.page').forEach(x=>x.classList.add('hidden'));document.querySelector('#page-'+b.dataset.page).classList.remove('hidden');document.querySelector('#title').textContent=pages[b.dataset.page][0];document.querySelector('#subtitle').textContent=pages[b.dataset.page][1];render()});
function refresh(){return api('/api/bootstrap').then(x=>{state=x;fillSelects();render();let n=x.sync?.pending||0;document.querySelector('#sync').textContent=n?`● Excel: ${n} в очереди`:'● SQLite · Excel синхронизирован'})}function fillSelects(){const opt=(a,first='')=>first+a.map(x=>`<option>${esc(x)}</option>`).join('');const radius=document.querySelector('#o-radius'),selectedRadius=radius.value||'R13',wheels=document.querySelector('#o-wheels'),selectedWheels=wheels.value||'4';radius.innerHTML=opt(['R13','R14','R15','R16','R17','R18','R19','R20','R21','R22','МОТО']);radius.value=[...radius.options].some(x=>x.value===selectedRadius)?selectedRadius:'R13';wheels.value=[...wheels.options].some(x=>x.value===selectedWheels)?selectedWheels:'4';for(let id of ['o-payment','e-pay','a-pay'])document.querySelector('#'+id).innerHTML=opt(state.payments);document.querySelector('#a-master').innerHTML=opt(state.employees);const expenseCategories=state.expense_categories||['Хознужды','Расходники','Аренда','Краска и материалы','Коммуналка','Прочий расход'];document.querySelector('#e-cat').innerHTML=opt(expenseCategories);renderExpenseCategories();const today=new Date(Date.now()-new Date().getTimezoneOffset()*60000).toISOString().slice(0,10);document.querySelector('#o-date').value ||= today;document.querySelector('#a-date').value ||= today;document.querySelector('#e-date').value ||= today;document.querySelector('#ref-employees').value=(state.masters||state.employees||[]).join('\\n');document.querySelector('#ref-excel').value=state.excel_path||'';document.querySelector('#ref-model').value=state.neurozal_model||state.model||state.neuro_model||'gemini-3.8-flash';const telegramInput=document.querySelector('#ref-telegram-ids');if(!telegramInput.dataset.dirty)telegramInput.value=[...(state.admin_ids||[]),...(state.manager_ids||[])].join(', ');document.querySelector('#ref-key').placeholder='Оставьте пустым, чтобы не менять сохранённый ключ'}
function fieldValue(selector,root=document){const el=root?.querySelector(selector);return el?el.value:''}function fieldNumber(selector,root=document){const value=fieldValue(selector,root);return value===''?0:Number(value)||0}function addService(){let row=document.createElement('div');row.className='service-row';row.innerHTML=`<select class="svc">${state.services_catalog.map(x=>`<option>${esc(x)}</option>`).join('')}</select><input class="amount" type="number" min="0" placeholder="Приход" autocomplete="off"><select class="service-master">${state.employees.map(x=>`<option>${esc(x)}</option>`).join('')}</select><select class="service-master2"><option value="">&#8212; Нет &#8212;</option>${state.employees.map(x=>`<option>${esc(x)}</option>`).join('')}</select><input class="salary" type="number" min="0" placeholder="ЗП Мастер 1" autocomplete="off"><input class="salary2" type="number" min="0" placeholder="ЗП Мастер 2" autocomplete="off" style="display:none"><span class="calc">—</span><button class="danger" onclick="this.parentElement.remove();calcTotal()">×</button>`;row.querySelectorAll('input,select').forEach(el=>el.addEventListener('input',()=>{if(el.classList.contains('salary'))el.dataset.edited='1';calcRow(row)}));document.querySelector('#service-list')?.appendChild(row);calcRow(row)}function calcRow(row){if(!row)return;let svc=fieldValue('.svc',row),amount=fieldNumber('.amount',row),r=fieldValue('#o-radius'),w=fieldNumber('#o-wheels'),rates=state.rates?.[svc],isPct=['Правка','Сварка','Димет','Шиномонтаж'].includes(svc);let rate=rates?.[r];let val=isPct?amount*.35:(rate?rate/4*w:0);let sal=row.querySelector('.salary');if(sal&&!sal.dataset.edited)sal.value=val?Math.round(val*100)/100:'';let master2Val=fieldValue('.service-master2',row),sal2=row.querySelector('.salary2');if(sal2){sal2.style.display=master2Val&&master2Val!=='— Нет —'?'':'none';if(!master2Val||master2Val==='— Нет —'){sal2.value='';if(sal2.dataset)delete sal2.dataset.edited}}if(sal2&&sal2.style.display!=='none'&&!sal2.dataset.edited){sal2.value=val?Math.round(val*100)/100:''}const calc=row.querySelector('.calc');if(calc)calc.textContent=isPct?'35%':rate?'Ставка '+rate:'Ручной ввод';calcTotal()}function calcTotal(){const total=document.querySelector('#order-total');if(total)total.textContent=money([...document.querySelectorAll('.amount')].reduce((s,x)=>s+(Number(x?.value)||0),0))}document.querySelector('#o-radius')?.addEventListener('change',()=>document.querySelectorAll('#service-list .service-row').forEach(row=>{const sal=row.querySelector('.salary');if(sal)delete sal.dataset.edited;calcRow(row)}));document.querySelector('#o-wheels')?.addEventListener('change',()=>document.querySelectorAll('#service-list .service-row').forEach(row=>{const sal=row.querySelector('.salary');if(sal)delete sal.dataset.edited;calcRow(row)}));document.querySelector('#o-status')?.addEventListener('change',e=>document.querySelector('#payment-field')?.classList.toggle('hidden',e.target.value!=='Оплачено сразу'));function servicesForm(){return [...document.querySelectorAll('#service-list .service-row')].map(row=>({name:fieldValue('.svc',row),amount:fieldNumber('.amount',row),master:fieldValue('.service-master',row),master2:fieldValue('.service-master2',row),salary:fieldNumber('.salary',row),salary2:fieldNumber('.salary2',row)})).filter(item=>item.amount>0)}async function saveOrder(){try{const today=new Date(Date.now()-new Date().getTimezoneOffset()*60000).toISOString().slice(0,10);const data={date:fieldValue('#o-date')||today,client:fieldValue('#o-client').trim(),radius:fieldValue('#o-radius')||'R13',wheels:fieldNumber('#o-wheels')||4,status:fieldValue('#o-status')||'Оплачено сразу',payment:fieldValue('#o-payment')||'Наличные',services:servicesForm()};if(!data.client)throw Error('Укажите клиента');if(!data.services.length)throw Error('Добавьте сумму хотя бы по одной работе');const result=await api('/api/orders',{method:'POST',body:JSON.stringify(data)});toast('Заказ №'+result.id+' сохранён · '+money(result.total));const client=document.querySelector('#o-client');if(client)client.value='';const list=document.querySelector('#service-list');if(list)list.innerHTML='';calcTotal();await refresh()}catch(e){toast(e.message)}}
function table(headers,rows){return `<table><thead><tr>${headers.map(x=>`<th>${x}</th>`).join('')}</tr></thead><tbody>${rows||'<tr><td colspan="8" class="empty">Пока нет записей</td></tr>'}</tbody></table>`}function renderWaiting(){let q=(document.querySelector('#waiting-search')?.value||'').trim().toLowerCase(),o=state.orders.filter(x=>x.status==='Готово, ожидает выдачи и оплаты'&&(!q||`${x.client} ${x.radius} ${x.date}`.toLowerCase().includes(q)));document.querySelector('#wait-count').textContent=o.length+' заказов';let rows=o.map(x=>{let sv=state.services.filter(s=>s.order_id===x.id),days=Math.max(0,Math.floor((Date.now()-new Date(x.date+'T00:00:00').getTime())/86400000));return `<tr><td>${esc(x.date)}</td><td><b>${esc(x.client)}</b></td><td>${esc(x.radius)} · ${x.wheels} шт.</td><td>${sv.map(s=>esc(s.name)).join(', ')}</td><td><input id="pay-amount-${x.id}" type="number" min="0" step="1" value="${Number(x.total)||0}" aria-label="Итоговая сумма оплаты" autocomplete="off"></td><td>${days} дн.</td><td><select id="pay-${x.id}">${state.payments.map(p=>`<option>${p}</option>`).join('')}</select><button onclick="takePay(${x.id})">Принять оплату</button></td></tr>`}).join('');document.querySelector('#waiting-table').innerHTML=table(['Дата','Клиент / авто','Диски','Работы','Долг','На складе','Оплата'],rows)}async function takePay(id){try{await api('/api/orders/'+id+'/pay',{method:'POST',body:JSON.stringify({payment:document.querySelector('#pay-'+id).value,amount:Number(document.querySelector('#pay-amount-'+id).value)})});toast('Оплата принята · ЗП повторно не начислялась');await refresh()}catch(e){toast(e.message)}}
function renderExpenses(){document.querySelector('#expenses-table').innerHTML=table(['Дата','Категория','Комментарий / мастер','Сумма','Способ',''],state.expenses.map(x=>`<tr><td>${x.date}</td><td>${esc(x.category)}</td><td>${esc((x.master?x.master+' · ':'')+x.comment)}</td><td>${money(x.amount)}</td><td>${esc(x.payment)}</td><td><button class="danger" onclick="deleteOp('expense',${x.id})">&#10005;</button></td></tr>`).join(''))}async function saveExpense(){try{await api('/api/expenses',{method:'POST',body:JSON.stringify({date:document.querySelector('#e-date').value,category:document.querySelector('#e-cat').value,comment:document.querySelector('#e-comment').value,amount:+document.querySelector('#e-amount').value,payment:document.querySelector('#e-pay').value})});toast('Расход сохранён');document.querySelector('#e-amount').value='';await refresh()}catch(e){toast(e.message)}}async function saveAdvance(){try{await api('/api/payouts',{method:'POST',body:JSON.stringify({category:'Аванс мастеру',master:document.querySelector('#a-master').value,comment:document.querySelector('#a-comment').value,amount:Number(document.querySelector('#a-amount').value),payment:document.querySelector('#a-pay').value,date:document.querySelector('#a-date').value||new Date().toISOString().slice(0,10)})});toast('Аванс отражён в расходах и взаиморасчётах');await refresh()}catch(e){toast(e.message)}}function payrollPeriod(){let period=document.querySelector('#period').value,now=new Date(),userFrom=document.querySelector('#payroll-from')?.value,userTo=document.querySelector('#payroll-to')?.value;let begin,end,label;if(userFrom&&userTo){begin=new Date(userFrom+'T00:00:00');end=new Date(userTo+'T23:59:59');label=`${userFrom.split('-').reverse().join('.')} — ${userTo.split('-').reverse().join('.')}`}else if(period==='prev'){begin=new Date(now.getFullYear(),now.getMonth()-1,1);end=new Date(now.getFullYear(),now.getMonth(),1);label=new Date(now.getFullYear(),now.getMonth()-1,1).toLocaleDateString('ru-RU',{month:'long',year:'numeric'})}else if(period==='month'){begin=new Date(now.getFullYear(),now.getMonth(),1);end=new Date(now.getFullYear(),now.getMonth()+1,1);label=now.toLocaleDateString('ru-RU',{month:'long',year:'numeric'})}else{begin=new Date(2000,0,1);end=new Date(9999,0,1);label='Весь период'}return {begin,end,label}}function payrollData(master){let {begin,end}=payrollPeriod(),allOutstanding=document.querySelector('#period').value==='all',sv=state.services.filter(s=>(s.master===master||s.master2===master)&&state.orders.some(o=>o.id===s.order_id&&(allOutstanding||new Date(o.date+'T00:00:00')>=begin&&new Date(o.date+'T00:00:00')<end))),payouts=state.payouts.filter(p=>p.master===master&&(allOutstanding||new Date(p.date+'T00:00:00')>=begin&&new Date(p.date+'T00:00:00')<end)),adv=payouts.filter(p=>p.period!=='Выплата'),paid=payouts.filter(p=>p.period==='Выплата'),earned=sv.reduce((a,x)=>a+(x.master===master?(+x.salary||0):(+x.salary2||0)),0),advTotal=adv.reduce((a,x)=>a+(+x.amount||0),0),paidTotal=paid.reduce((a,x)=>a+(+x.amount||0),0);return {sv,adv,earned,advTotal,paidTotal,net:earned-advTotal-paidTotal}}function renderPayroll(){let rows=state.employees.map(m=>{let d=payrollData(m);return `<tr><td><b>${esc(m)}</b></td><td>${money(d.earned)}</td><td>${money(d.advTotal)}</td><td><b>${money(d.net)}</b></td><td><button class="print-control" onclick="printPayroll('${esc(m)}')">🖨 Печать</button> <button class="payroll-action" ${d.net<=0?'disabled':''} onclick="closePeriod('${esc(m)}',${d.net})">Отметить выплату</button></td></tr>`}).join('');document.querySelector('#payroll-table').innerHTML=table(['Мастер','Начислено','Авансы за период','К выдаче','Действие'],rows);let {begin,end}=payrollPeriod();let payouts=state.payouts.filter(p=>p.period==='Выплата'&&new Date(p.date+'T00:00:00')>=begin&&new Date(p.date+'T00:00:00')<end).sort((a,b)=>b.date.localeCompare(a.date));let history=payouts.map(p=>`<tr><td>${esc(p.date)}</td><td>${esc(p.master)}</td><td>${money(p.amount)}</td></tr>`).join('');document.querySelector('#payout-history-table').innerHTML=table(['Дата','Мастер','Выплаченная сумма'],history)}function printPayroll(master=''){const {label}=payrollPeriod();const masters=master?[master]:state.employees;const issued=new Date().toLocaleDateString('ru-RU');const sections=masters.map(m=>{const d=payrollData(m);const works=d.sv.map(s=>{const o=state.orders.find(x=>x.id===s.order_id)||{};const earned=s.master===m?(+s.salary||0):(+s.salary2||0);return `<tr><td>${esc(o.date||'')}</td><td>${esc(o.client||'')}</td><td>${esc(s.name||'')}</td><td>${esc((o.radius||'')+' · '+(o.wheels??'')+' диска')}</td><td class="num">${money(earned)}</td></tr>`}).join('')||'<tr><td colspan="5" class="empty">За период начислений нет</td></tr>';const advances=d.adv.map(p=>`<tr><td>${esc(p.date||'')}</td><td>${esc(p.period||'Аванс')}</td><td class="num">${money(p.amount)}</td></tr>`).join('')||'<tr><td colspan="3" class="empty">Авансов нет</td></tr>';return `<section class="sheet"><h2>${master?'Мастер: '+esc(m):'Мастер: '+esc(m)}</h2><p class="period">Период: ${esc(label)}</p><h3>Выполненные работы</h3><table><thead><tr><th>Дата</th><th>Авто / клиент</th><th>Услуга</th><th>Радиус / диски</th><th>Начислено</th></tr></thead><tbody>${works}</tbody></table><h3>Выданные авансы</h3><table><thead><tr><th>Дата</th><th>Основание</th><th>Сумма</th></tr></thead><tbody>${advances}</tbody></table><div class="totals"><div><span>Начислено</span><strong>${money(d.earned)}</strong></div><div><span>Выдано авансов</span><strong>${money(d.advTotal)}</strong></div><div class="net"><span>Итого к выплате на руки</span><strong>${money(d.net)}</strong></div></div><p class="signature">Подпись мастера: ____________________________ &nbsp;&nbsp; Дата: ______________</p></section>`}).join('');const win=window.open('','_blank');if(!win){toast('Разрешите всплывающее окно для печати');return}const title=master?`Расчётный лист — ${esc(master)}`:'Ведомость ЗП — все мастера';win.document.open();win.document.write(`<!doctype html><html lang="ru"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>${title}</title><style>body{font:14px/1.45 Arial,sans-serif;color:#18221e;margin:28px}h1{font-size:23px;margin:0 0 7px}h2{font-size:18px;margin:24px 0 4px}.meta{color:#52615a;margin-bottom:22px}.sheet{break-after:page}.sheet:last-child{break-after:auto}.period{margin:3px 0 12px;color:#52615a}h3{font-size:15px;margin:18px 0 7px}table{border-collapse:collapse;width:100%;font-size:12px}th,td{border:1px solid #aab4ae;padding:7px;text-align:left}th{background:#edf2ee}.num{text-align:right;white-space:nowrap}.empty{text-align:center;color:#64726a}.totals{display:flex;gap:18px;margin-top:18px;padding:14px;background:#f0f5f1;border:1px solid #d5ded8;border-radius:8px}.totals>div{flex:1;display:flex;flex-direction:column;gap:5px}.totals span{color:#59665f;font-size:12px}.totals strong{font-size:17px}.totals .net strong{font-size:21px}.signature{margin-top:35px;white-space:nowrap}@page{size:A4;margin:15mm}@media print{body{margin:0}.sheet{padding:0 0 8mm}}</style></head><body><h1>Расчётный лист / Ведомость ЗП — Студия PROTECTOR</h1><div class="meta">Дата формирования: ${esc(issued)} &nbsp;·&nbsp; ${master?'Расчётный лист мастера':'Сводка по всем мастерам'} &nbsp;·&nbsp; Период: ${esc(label)}</div>${sections}<script>window.addEventListener('load',()=>setTimeout(()=>window.print(),250));<\\/script></body></html>`);win.document.close()}async function closePeriod(master,amount){try{await api('/api/payouts/close',{method:'POST',body:JSON.stringify({category:'Выплата ЗП',master,amount:Number(amount),payment:'Наличные'})});toast('Выплата зафиксирована в истории');await refresh()}catch(e){toast(e.message)}}
function renderJournal(){let userFrom=document.querySelector('#journal-from')?.value,userTo=document.querySelector('#journal-to')?.value;let dateFilter=null;if(userFrom&&userTo){let from=new Date(userFrom+'T00:00:00'),to=new Date(userTo+'T23:59:59');dateFilter=(dateStr)=>{let d=new Date(dateStr+'T00:00:00');return d>=from&&d<=to}}let paid=state.orders.filter(o=>o.status==='Оплачено сразу'&&(!dateFilter||dateFilter(o.date))),income=paid.reduce((a,x)=>a+x.total,0),exp=state.expenses.filter(e=>!dateFilter||dateFilter(e.date)).reduce((a,x)=>a+x.amount,0),debt=state.orders.filter(o=>o.status!=='Оплачено сразу'&&(!dateFilter||dateFilter(o.date))).reduce((a,x)=>a+x.total,0),salary=state.services.reduce((a,x)=>a+(x.salary||0)+(x.salary2||0),0);document.querySelector('#m-income').textContent=money(income);document.querySelector('#m-expense').textContent=money(exp);document.querySelector('#m-debt').textContent=money(debt);document.querySelector('#m-profit').textContent=money(income-exp-salary);let buckets={'Наличные':0,'Карта СБ':0,'Расчётный счёт':0};paid.forEach(o=>{let k=o.payment==='По РС'?'Расчётный счёт':o.payment;buckets[k]=(buckets[k]||0)+(Number(o.total)||0)});state.expenses.forEach(e=>{let k=e.payment==='По РС'?'Расчётный счёт':e.payment;if(k in buckets)buckets[k]-=Number(e.amount)||0});document.querySelector('#payment-balances').textContent=`Остатки: Наличные — ${money(buckets['Наличные'])} · Карта СБ — ${money(buckets['Карта СБ'])} · Расчётный счёт — ${money(buckets['Расчётный счёт'])}`;let q=(document.querySelector('#journal-search')?.value||'').trim().toLowerCase(),rows=[...state.orders.filter(o=>(!dateFilter||dateFilter(o.date))&&(!q||`${o.client} ${o.radius} ${o.date}`.toLowerCase().includes(q))).map(o=>`<tr><td>${o.date}</td><td>Заказ-наряд</td><td>${esc(o.client)} · ${esc(o.radius)} · ${o.wheels} диска</td><td>${money(o.total)}</td><td>${esc(o.status)}${o.payment?' · '+esc(o.payment):''}</td><td><button class="danger" onclick="deleteOp('order',${o.id})">Удалить</button></td></tr>`),...state.expenses.filter(e=>(!dateFilter||dateFilter(e.date))&&(!q||`${e.comment} ${e.category} ${e.master||''}`.toLowerCase().includes(q))).map(e=>`<tr><td>${e.date}</td><td>Расход</td><td>${esc(e.category)} · ${esc(e.comment)}</td><td>−${money(e.amount)}</td><td>${esc(e.payment)}</td><td><button class="danger" onclick="deleteOp('expense',${e.id})">Удалить</button></td></tr>`)].join('');document.querySelector('#journal-table').innerHTML=table(['Дата','Тип','Описание','Сумма','Статус / оплата',''],rows)}async function deleteOp(k,id){if(!confirm('Удалить запись?'))return;try{await api(`/api/operations/${k}/${id}`,{method:'DELETE'});toast('Запись удалена из локального журнала');await refresh()}catch(e){toast(e.message)}}
function renderRates(){let radii=['R13','R14','R15','R16','R17','R18','R19','R20','R21','R22','МОТО'],data=state.rates||{};document.querySelector('#rates-table').innerHTML=table(['Услуга',...radii],Object.keys(data).map((s,i)=>`<tr><td>${esc(s)}</td>${radii.map(r=>`<td><input class="rate-input" data-service="${esc(s)}" data-radius="${r}" type="number" autocomplete="off" value="${data[s][r]??''}"></td>`).join('')}</tr>`).join(''))}function renderExpenseCategories(){const root=document.querySelector('#expense-categories-list');if(!root)return;root.innerHTML=(state.expense_categories||[]).map((name,index)=>`<div class="category-item"><span>${esc(name)}</span><button type="button" class="danger" aria-label="Удалить категорию ${esc(name)}" onclick="removeExpenseCategory(${index})">&#215;</button></div>`).join('')||'<div class="sub">Категорий пока нет</div>'}async function persistExpenseCategories(categories){const result=await api('/api/expense-categories',{method:'PUT',body:JSON.stringify({categories})});state.expense_categories=result.expense_categories;const select=document.querySelector('#e-cat');if(select)select.innerHTML=state.expense_categories.map(x=>`<option>${esc(x)}</option>`).join('');renderExpenseCategories()}async function addExpenseCategory(){const input=document.querySelector('#ref-new-category'),name=(input?.value||'').trim();if(!name)return;if((state.expense_categories||[]).some(x=>x.toLowerCase()===name.toLowerCase())){toast('Такая категория уже есть');return}try{await persistExpenseCategories([...(state.expense_categories||[]),name]);if(input)input.value='';toast('Категория добавлена')}catch(e){toast(e.message)}}async function removeExpenseCategory(index){const categories=[...(state.expense_categories||[])];categories.splice(index,1);try{await persistExpenseCategories(categories);toast('Категория удалена')}catch(e){toast(e.message)}}document.querySelector('#ref-telegram-ids').addEventListener('input',e=>e.target.dataset.dirty='1');async function saveRefs(){try{const telegramInput=document.querySelector('#ref-telegram-ids'),telegramIds=telegramInput.value.split(',').map(x=>x.trim()).filter(Boolean);if(telegramIds.some(x=>!/^[0-9]+$/.test(x)||!Number.isSafeInteger(Number(x))||Number(x)<=0))throw Error('Telegram ID должен быть положительным целым числом');let telegramSettings={};if(telegramInput.dataset.dirty){const ids=[...new Set(telegramIds.map(Number))];telegramSettings={admin_ids:ids.slice(0,1),manager_ids:ids.slice(1)}}let rates={};document.querySelectorAll('.rate-input').forEach(x=>(rates[x.dataset.service]??={})[x.dataset.radius]=x.value===''?null:+x.value);await api('/api/settings',{method:'PUT',body:JSON.stringify({...telegramSettings,excel_path:document.querySelector('#ref-excel').value,neurozal_model:document.querySelector('#ref-model').value||'gemini-3.8-flash',neuro_model:document.querySelector('#ref-model').value||'gemini-3.8-flash',model:document.querySelector('#ref-model').value||'gemini-3.8-flash',neurozal_api_key:document.querySelector('#ref-key').value,neuro_api_key:document.querySelector('#ref-key').value,api_key:document.querySelector('#ref-key').value,employees:document.querySelector('#ref-employees').value.split('\\n').map(x=>x.trim()).filter(Boolean),masters:document.querySelector('#ref-employees').value.split('\\n').map(x=>x.trim()).filter(Boolean),rates})});delete telegramInput.dataset.dirty;toast('Справочники сохранены');await refresh()}catch(e){toast(e.message)}}function clearPayrollDates(){document.querySelector('#payroll-from').value='';document.querySelector('#payroll-to').value='';renderPayroll()}function clearJournalDates(){document.querySelector('#journal-from').value='';document.querySelector('#journal-to').value='';renderJournal()}function render(){renderWaiting();renderExpenses();renderPayroll();renderJournal();renderRates()}let chatBusy=false;
async function sendChat(){
 if(chatBusy)return;
 const i=document.querySelector('#chat-input'),btn=document.querySelector('#chat-send'),chat=document.querySelector('#chat'),txt=(i?.value||'').trim();
 if(!txt||!chat)return;
 let typing;
 chatBusy=true;
 try{
  // Let the server finish SSE or return the provider's exact error.
  if(i)i.disabled=true;
  if(btn)btn.disabled=true;
  messages.push({role:'user',content:txt});
  chat.insertAdjacentHTML('beforeend',`<div class="bubble me">${esc(txt)}</div>`);
  if(i)i.value='';
  typing=document.createElement('div');
  typing.id='chat-typing';
  typing.className='bubble typing';
  typing.textContent='Печатает ответ...';
  chat.appendChild(typing);
  chat.scrollTop=chat.scrollHeight||99999;
  const x=await api('/api/avito',{method:'POST',body:JSON.stringify({messages})});
  const rep=String((x&&(x.reply||x.response||x.answer))||'[Ошибка NeuroZal: проверьте статус ключа в кабинете или связь]');
  if(!rep.startsWith('[Ошибка'))messages.push({role:'assistant',content:rep});
  chat.insertAdjacentHTML('beforeend',`<div class="bubble">${esc(rep)}</div>`);
 }catch(e){
  const error=e.message;
  chat.insertAdjacentHTML('beforeend',`<div class="bubble">[Ошибка NeuroZal: ${esc(error)}]</div>`);
  toast(error);
 }finally{
  chatBusy=false;
  if(i)i.disabled=false;
  if(btn)btn.disabled=false;
  if(typing)typing.remove();
  chat.scrollTop=chat.scrollHeight||99999;
  if(i)i.focus();
 }
}
refresh().then(()=>addService());setInterval(refresh,15000);
</script></body></html>'''
