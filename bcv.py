import requests,json,re
from bs4 import BeautifulSoup
from pathlib import Path
p=Path(__file__).resolve().parent/'bcv.json'
r=requests.get('https://www.bcv.org.ve/',timeout=30);r.raise_for_status();s=BeautifulSoup(r.text,'html.parser');rate=s.select_one('#dolar strong');date=s.select_one('.date-display-single');assert rate and date,'BCV sin campos esperados';v=float(rate.get_text(strip=True).replace('.','').replace(',','.'));assert v>0;p.write_text(json.dumps({'rate':v,'date':date.get('content') or date.get_text(strip=True),'source':'https://www.bcv.org.ve/'}))
