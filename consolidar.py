import json,sys,re,unicodedata
from pathlib import Path
from collections import defaultdict
from datetime import datetime,timedelta
import openpyxl
root=Path(__file__).resolve().parent; src=Path(sys.argv[1]) if len(sys.argv)>1 else root/'fuentes'
def rows(name):
 p=src/name
 if p.suffix=='.xls':
  import xlrd
  w=xlrd.open_workbook(p); s=w.sheet_by_index(0); return [s.row_values(i) for i in range(s.nrows)]
 w=openpyxl.load_workbook(p,read_only=True,data_only=True); s=w.active;s.reset_dimensions();return [tuple(r)+(None,)*max(0,83-len(r)) for r in s.values]
def norm(v):return ''.join(c for c in unicodedata.normalize('NFKD',str(v or '').upper().strip()) if not unicodedata.combining(c))
def key(v):return str(v or '').removesuffix('.0').lstrip('0')
def n(v):
 try:return float(v or 0)
 except:return 0
def date(v):
 if isinstance(v,(int,float)):return (datetime(1899,12,30)+timedelta(days=v)).date().isoformat()
 s=str(v or '');return s[6:10]+'-'+s[3:5]+'-'+s[:2] if re.match(r'\d\d/\d\d/\d{4}',s) else s[:10]
teams={'Roraima Salazar':['Jeinny Nieto','Betzi Sanchez','Maylin Gutierrez','Enllys Navarro'],'Danny La Cruz':['Alexander Borges','Deyber Alcantara','Zulexis Mendoza','Luis Frias'],'Directo Oficina':['Keiber Betancourt','Yeison Umbria','Lisbeth Ferrer','Mary Suarez','Directo Oficina'],'Jecsis Graterol':['Manuel Montilla','Jefferson Prieto','Ricardo Gonzalez','Sugei Vega']}
def vendor(v):
 a=norm(v);return next((p for ps in teams.values() for p in ps if norm(p)==a or (len(p.split())==2 and all(t in a.split() for t in norm(p).split()))),'Directo Oficina' if a=='DIRECTO' else str(v or 'Sin vendedor'))
def coord(v):return next((c for c,ps in teams.items() if v in ps),'Sin asignar')
def business(a):
 ls=sorted({x.get('line','Sin clasificación') for x in a});return ls[0] if len(ls)==1 else 'Varias líneas' if ls else 'Sin clasificación'
out=[]; warnings=[]; invoices=defaultdict(list); notes=defaultdict(list); seen=set()
def add(kind,doc,dt,v,amount,**kw):
 v=vendor(v);r=dict(kind=kind,doc=str(doc),date=dt,vendor=v,coord=coord(v),amount=round(abs(amount),4),**kw);r.setdefault('line','Sin clasificación');out.append(r);return r
ret=defaultdict(set);wh=defaultdict(set)
for r in rows('LISTA DE PRECIOS DETALLISTA.xlsx')[5:]:
 if r[0]:ret[key(r[0])].add(n(r[14]))
for r in rows('LISTA DE PRECIOS MAYORISTA.xlsx')[7:]:
 if r[0]:wh[(key(r[0]),norm(r[2]))].add(n(r[9]))
for r in rows('VENTAS MOBILVENDOR.xlsx')[1:]:
 if not r[1]:continue
 k=(key(r[1]),norm(r[48]));typ=norm(r[34]);
 if typ=='NC':notes[key(r[1])].append(r);continue
 if typ!='VT':continue
 gross=abs(n(r[17])*n(r[22]));p=n(r[27]);v=vendor(r[43]);prices=wh[(key(r[4]),norm(r[18]))] if norm(r[38])=='MAYORISTA' else ret[key(r[4])] if norm(r[38])=='DETALLISTA' else set()
 a=add('venta','MV-'+k[0],date(r[2]),v,gross*p/100,gross=gross,pct=p,product=str(r[5]),qty=n(r[17]),source='Mobilvendor',line=str(r[15] or 'Sin clasificación').strip(),price=n(r[22]),reference=next(iter(prices)) if len(prices)==1 else None,special=v in ['Yeison Umbria','Keiber Betancourt'],period='');invoices[k].append(a)
for r in rows('DEVOLUCIONES TOTALES.xlsx')[7:]:
 if not r[0]:continue
 k=(key(r[0]),norm(r[2]));seen.add(k);a=invoices.get(k,[]);add('total','MV-'+k[0],date(r[6]),a[0]['vendor'] if a else r[5],n(r[8]),period=a[0]['date'][:7] if a else date(r[6])[:7],product='; '.join(sorted({x['product'] for x in a})) or 'Sin detalle',source='Devoluciones totales',line=business(a),qty=sum(x['qty'] for x in a))
for r in rows('DEVOLUCIONES.xlsx')[9:]:
 if not r[0] or norm(r[8])!='COMPLETO':continue
 k=(key(r[42]),norm(r[11]));a=invoices.get(k,[]);v=a[0]['vendor'] if a else r[22];fin=norm(r[45])=='NOTA FINANCIERA';kind='pronto' if fin and 'PRONTO PAGO' in norm(r[5]) else 'financiera' if fin else 'parcial';
 if kind=='parcial' and k in seen:continue
 detail=notes.get(key(r[4]),[]);add(kind,'MV-'+k[0],date(r[6]),v,n(r[36]),period=a[0]['date'][:7] if a else 'Sin verificar',product='; '.join(sorted({str(x[5]) for x in detail})) or 'Sin detalle',qty=sum(abs(n(x[17])) for x in detail),source='Devoluciones',line=business([{'line':str(x[15] or 'Sin clasificación').strip()} for x in detail]) if detail and kind=='parcial' else business(a),note=str(r[4]),expected=sum(x['gross']-x['amount'] for x in a)*.02 if a and kind=='pronto' else None)
try:
 b=rows('VENTAS MODULO B.xls'); print('Modulo B headers:',b[0]);
 for r in b[1:]:
  if not r[5]:continue
  v=vendor(r[23]);gross=abs(n(r[34])*n(r[44]));p=n(r[46]);doc='B-'+key(r[5]);
  if n(r[34])>0:add('venta',doc,date(r[3]),v,gross*p/100,gross=gross,pct=p,product=str(r[30]),qty=n(r[34]),source='Modulo B',special=v in ['Yeison Umbria','Keiber Betancourt'],period='')
  if n(r[35])>0:add('parcial',doc,date(r[2]),v,abs(n(r[35])*n(r[44])*(1-p/100)),period=date(r[3])[:7],product=str(r[30]),qty=n(r[35]),source='Modulo B')
 warnings.append('Modulo B: validar columnas de precio, producto y solapamiento antes de uso oficial.')
except ImportError:warnings.append('Modulo B no procesado: instalar xlrd y ejecutar nuevamente.')
(root/'consolidado.json').write_text(json.dumps(dict(rows=out,warnings=warnings,teams=teams),ensure_ascii=False),encoding='utf8');print(len(out),warnings)
(root/'embedded.js').write_text('window.REPORT='+ (root/'consolidado.json').read_text(encoding='utf8')+';',encoding='utf8')
