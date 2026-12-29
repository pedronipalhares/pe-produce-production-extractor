"""MIDAGRI monthly avocado, mango and blueberry production from official XLSX."""
from __future__ import annotations

from io import BytesIO
import re
import hashlib
import zipfile
import pandas as pd
from bs4 import BeautifulSoup
from curl_cffi import requests as browser_requests

from import_utils import _ensure_utils_import
from produce_sources.common import ROOT, publish

PUBLICATION = 'https://www.gob.pe/institucion/midagri/informes-publicaciones/7910469-boletin-estadistico-mensual-el-agro-en-cifras-2026'
MONTHS = ['Ene','Feb','Mar','Abr','May','Jun','Jul','Ago','Set','Oct','Nov','Dic']
SPANISH = {'enero':1,'febrero':2,'marzo':3,'abril':4,'mayo':5,'junio':6,'julio':7,'agosto':8,'setiembre':9,'septiembre':9,'octubre':10,'noviembre':11,'diciembre':12}


def parse_c19(workbook, published_period):
    book = pd.ExcelFile(workbook)
    sheet = next((s for s in book.sheet_names if re.sub(r'[^0-9]', '', s) == '19'), None)
    if sheet is None:
        raise RuntimeError('MIDAGRI agriculture workbook lacks table C.19')
    data = pd.read_excel(book, sheet_name=sheet, header=None)
    header = data.index[data.iloc[:,0].astype(str).str.strip().eq('Cultivos')]
    if len(header) == 0:
        raise RuntimeError('MIDAGRI C.19 crop header changed')
    head = data.iloc[header[0]]
    columns = {str(v).strip(): i for i,v in enumerate(head) if str(v).strip() in MONTHS}
    if len(columns) != 12:
        raise RuntimeError('MIDAGRI C.19 no longer has twelve distinct month columns')
    crops = data.iloc[header[0]+1:].copy()
    crops.iloc[:,0] = crops.iloc[:,0].ffill()
    output = []
    for _, r in crops.iterrows():
        crop = str(r.iloc[0]).strip()
        year = pd.to_numeric(r.iloc[1], errors='coerce')
        if crop not in {'Palta','Mango','Arándano'} or pd.isna(year):
            continue
        for month in MONTHS:
            value = pd.to_numeric(r.iloc[columns[month]], errors='coerce')
            if pd.notna(value):
                output.append({'DATE':f'{int(year)}-{MONTHS.index(month)+1:02d}-01',
                               'CROP':crop,'PRODUCTION_TONNES':value,
                               'PUBLISHED_PERIOD':published_period,
                               'SOURCE':'MIDAGRI El Agro en Cifras C.19'})
    return pd.DataFrame(output)


def parse_zip(blob, published_period):
    with zipfile.ZipFile(BytesIO(blob)) as archive:
        name = next((n for n in archive.namelist() if 'AGR' in n.upper() and n.lower().endswith('.xlsx')), None)
        if name is None:
            raise RuntimeError('MIDAGRI archive has no agricultural workbook')
        return parse_c19(BytesIO(archive.read(name)), published_period)


def public_get(url):
    try:
        response = browser_requests.get(url, impersonate='chrome', timeout=120)
    except Exception as exc:
        raise RuntimeError(f'MIDAGRI source unavailable ({type(exc).__name__})') from None
    if response.status_code != 200:
        raise RuntimeError(f'MIDAGRI public source returned HTTP {response.status_code}')
    return response


def discover_zip(html):
    links = list(dict.fromkeys(a['href'] for a in BeautifulSoup(html,'html.parser').select('a[href]') if '.zip' in a['href'].lower()))
    candidates = []
    for url in links:
        for name, month in SPANISH.items():
            match = re.search(rf'{name}-(20\d{{2}})', url, re.I)
            if match:
                candidates.append((f'{match.group(1)}-{month:02d}', url))
                break
    if not candidates:
        raise RuntimeError('No dated MIDAGRI Excel archive found')
    return max(candidates)


def fetch():
    # Follow the established annual publication compendium, including future years.
    html = public_get(PUBLICATION).text
    year = pd.Timestamp.today().year
    if year > 2026:
        soup = BeautifulSoup(html,'html.parser')
        newer = [a['href'] for a in soup.select('a[href]') if 'agro-en-cifras' in a['href'] and str(year) in a['href']]
        if newer:
            html = public_get(newer[0]).text
        else:
            raise RuntimeError(f'MIDAGRI {year} annual compendium requires a verified new publication URL')
    period, url = discover_zip(html)
    path = ROOT / 'cache' / 'produce' / f'peru-agro-{period}-{hashlib.sha256(url.encode()).hexdigest()[:12]}.zip'
    path.parent.mkdir(parents=True, exist_ok=True)
    if not path.exists():
        blob = public_get(url).content
        data = parse_zip(blob, period)
        path.write_bytes(blob)
    else:
        data = parse_zip(path.read_bytes(), period)
    data['SOURCE'] = url
    return data


def run():
    return publish(fetch(),'PE_PRODUCE_PRODUCTION_MONTHLY',keys=['DATE','CROP'],numeric=['PRODUCTION_TONNES'],
                   source=PUBLICATION,note='Monthly C.19 tonnes; avocado, mango and blueberry national production. Cumulative totals and blank future months excluded; current-year estimates can be revised.')

if __name__ == '__main__':
    run()
