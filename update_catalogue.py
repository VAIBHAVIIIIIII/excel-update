"""Portable Python 3.10+ automation. Standard library only; no Excel installation."""
import argparse
import csv
import hashlib
import json
import re
import unicodedata
import zipfile
from collections import Counter
from decimal import Decimal, InvalidOperation
from difflib import SequenceMatcher
from pathlib import Path
from excel_io import load

PRODUCT={'parent_product_name','item_code','price','mrp_price','stock','quantity','unit'}
FARMER={'product name','delivered qnty','unit','pack size','sale price','mrp'}
STOP={'natural','naturally','grown','fresh','pc','pcs','piece','leaves','leaf','for','curry'}

def numeric(value,label):
    text=str(value or '').strip() if value != 0 else '0'
    text=re.sub(r'^(?:₹|INR|Rs\.?)[ ]*','',text,flags=re.I)
    if not re.fullmatch(r'(?:\d+|\d{1,3}(?:,\d{3})+)(?:\.\d+)?',text):
        raise ValueError(f'Missing or invalid {label}: {value!r}')
    return Decimal(text.replace(',',''))

def tokens(name,aliases):
    name=unicodedata.normalize('NFKC',str(name)).casefold()
    name=re.sub(r'\([^)]*\)',' ',name)
    ts=re.findall(r'[^\W_]+',name)
    dictionary={'spinach':'palak',**aliases}
    return sorted({dictionary.get(t,t) for t in ts if t not in STOP and not t.isdigit()})

def name_score(a,b,aliases):
    a,b=tokens(a,aliases),tokens(b,aliases)
    if not a or not b:return 0
    if a==b:return 100
    # Sorted token comparison handles word order; typo similarity never implies certainty.
    exact=len(set(a)&set(b))
    fuzzy=sum(max(SequenceMatcher(None,t,u).ratio() for u in b) for t in a)/max(len(a),len(b))
    weighted=100*(.45*2*exact/(len(a)+len(b))+.55*fuzzy)
    spelling=100*SequenceMatcher(None,' '.join(a),' '.join(b)).ratio() if len(a)==len(b) else 0
    return round(max(weighted,spelling))

def pack(q,u):
    q=numeric(q,'pack size');u=str(u).strip().casefold()
    groups={'kg':('mass',1000),'kgs':('mass',1000),'kilogram':('mass',1000),
            'g':('mass',1),'gm':('mass',1),'gram':('mass',1),'grams':('mass',1),
            'l':('volume',1000),'ltr':('volume',1000),'liter':('volume',1000),
            'litre':('volume',1000),'ml':('volume',1),
            'piece':('piece',1),'pieces':('piece',1),'pc':('piece',1),'pcs':('piece',1),
            'bundle':('bundle',1),'bundles':('bundle',1)}
    if u not in groups:raise ValueError(f'Unknown unit: {u!r}')
    if q<=0:raise ValueError('Pack size must be positive')
    kind,mult=groups[u];return kind,q*mult

def execute(product,farmer,out,config):
    product,farmer,out=Path(product),Path(farmer),Path(out)
    if out.exists() and any(out.iterdir()):raise ValueError('Use an empty output directory to avoid overwriting a previous run')
    digest=lambda p:hashlib.sha256(p.read_bytes()).hexdigest()
    batch=digest(farmer)
    with zipfile.ZipFile(product) as z:
        history=json.loads(z.read('catalogue_update_history.json')) if 'catalogue_update_history.json' in z.namelist() else []
    if batch in history:raise ValueError('This exact delivery extract has already been applied')
    p,f=load(product,PRODUCT),load(farmer,FARMER)
    get=lambda row,sheet,h:row['values'].get(sheet['headers'][h],'')
    products=[r for r in p['rows'] if get(r,p,'parent_product_name').strip()]
    aliases=config.get('aliases',{})
    reports=[];plans=[]
    auto=config.get('auto_threshold',92);review=config.get('review_threshold',65);margin=config.get('margin',10)
    if not 0<=review<=auto<=100 or margin<0:raise ValueError('Invalid matching thresholds')
    for row in f['rows']:
        if all(not str(v).strip() for v in row['values'].values()):continue
        name=get(row,f,'product name')
        ranked=sorted([(name_score(name,get(r,p,'parent_product_name'),aliases),r) for r in products],key=lambda v:(-v[0],v[1]['row']))
        report={'farmer_row':row['row'],'farmer_product':name,'status':'','reason':'',
                'candidates':' | '.join(f"{get(r,p,'item_code')}: {get(r,p,'parent_product_name')} [{get(r,p,'quantity')} {get(r,p,'unit')}; score {s}]" for s,r in ranked[:3])}
        try:
            if not name.strip():raise ValueError('Missing product name')
            sale=numeric(get(row,f,'sale price'),'sale price');mrp=numeric(get(row,f,'mrp'),'MRP');delivered=numeric(get(row,f,'delivered qnty'),'delivered quantity')
            if sale>mrp:raise ValueError('Sale price exceeds MRP')
            if any(f['headers'][h] in row['formulas'] for h in ['sale price','mrp','delivered qnty','pack size']):raise ValueError('Formula in a required extract value; supply verified values')
            fp=pack(get(row,f,'pack size'),get(row,f,'unit'))
            override=config.get('matches',{}).get(name)
            if override:
                found=[r for r in products if get(r,p,'item_code')==override['item_code']]
                if len(found)!=1:raise ValueError('Reviewed item_code must identify exactly one product')
                chosen=found[0];reason='Explicit reviewed mapping'
                if fp!=pack(get(chosen,p,'quantity'),get(chosen,p,'unit')) and not override.get('allow_pack_mismatch'):raise ValueError('Reviewed unit/pack mismatch requires allow_pack_mismatch=true')
            else:
                if not ranked or ranked[0][0]<review:
                    report.update(status='UNMATCHED',reason='No sufficiently similar catalogue name');reports.append(report);continue
                viable=[]
                for score,r in ranked:
                    if score<review:continue
                    try:
                        if fp==pack(get(r,p,'quantity'),get(r,p,'unit')):viable.append((score,r))
                    except ValueError:continue
                if not viable or viable[0][0]<auto:raise ValueError('No high-confidence name with exact unit and pack size')
                score,chosen=viable[0]
                if len(viable)>1 and score-viable[1][0]<=margin:raise ValueError('Multiple plausible products; candidate scores are too close')
                reason=f'Name score {score}; exact pack/unit match'
            for h in ['price','mrp_price','stock']:
                if p['headers'][h] in chosen['formulas']:raise ValueError(f'Formula in target {h}; review required')
            code=get(chosen,p,'item_code')
            if sum(get(r,p,'item_code')==code for r in products)!=1:raise ValueError('Duplicate catalogue item_code')
            stock=numeric(get(chosen,p,'stock'),'existing stock')
            report.update(status='UPDATED',reason=reason,item_code=code,product_row=chosen['row'],
                old_sale=get(chosen,p,'price'),new_sale=sale,old_mrp=get(chosen,p,'mrp_price'),new_mrp=mrp,
                old_stock=stock,delivered=delivered,new_stock=stock+delivered)
            plans.append((report,chosen,sale,mrp,stock+delivered))
        except (ValueError,KeyError,InvalidOperation) as e:report.update(status='REVIEW',reason=str(e))
        reports.append(report)
    counts=Counter(r['row'] for _,r,*_ in plans)
    changes={};accepted=[]
    for report,r,sale,mrp,stock in plans:
        if counts[r['row']]>1:
            report.update(status='REVIEW',reason='Multiple delivery rows map to the same product; consolidate after checking duplicates');continue
        accepted.append(report)
        for h,v in [('price',sale),('mrp_price',mrp),('stock',stock)]:changes[p['headers'][h]+str(r['row'])]=str(v)
    # Surgical OOXML patch preserves every other cell, row, style, filter and ZIP part.
    with zipfile.ZipFile(product) as z:
        xml=z.read(p['part']).decode('utf-8')
        for address,value in changes.items():
            pattern=r'<c\b(?=[^>]*\br="'+re.escape(address)+r'")[^>]*(?:/>|>.*?</c>)'
            def replace(m):
                attrs=m.group().split('>',1)[0][2:].rstrip('/')
                attrs=re.sub(r'\s+t="[^"]*"','',attrs)
                return '<c'+attrs+'><v>'+value+'</v></c>'
            xml,count=re.subn(pattern,replace,xml,flags=re.S)
            if count!=1:raise ValueError(f'Missing or duplicated target cell: {address}')
        out.mkdir(parents=True,exist_ok=True)
        target=out/'Updated_Product.xlsx'
        with zipfile.ZipFile(target,'w',zipfile.ZIP_DEFLATED) as dest:
            for info in z.infolist():
                if info.filename!='catalogue_update_history.json':dest.writestr(info,xml.encode() if info.filename==p['part'] else z.read(info.filename))
            dest.writestr('catalogue_update_history.json',json.dumps(history+[batch]))
    cols=['farmer_row','farmer_product','status','reason','item_code','product_row','old_sale','new_sale','old_mrp','new_mrp','old_stock','delivered','new_stock','candidates']
    for filename,rows in [('Match_Report.csv',reports),('Manual_Review.csv',[r for r in reports if r['status']=='REVIEW']),('Unmatched_Products.csv',[r for r in reports if r['status']=='UNMATCHED'])]:
        with (out/filename).open('w',encoding='utf-8-sig',newline='') as handle:
            writer=csv.DictWriter(handle,fieldnames=cols);writer.writeheader();writer.writerows(rows)
    summary={'catalogue_products':len(products),'blank_catalogue_rows':len(p['rows'])-len(products),
        'extract_rows':len(reports),'updated':len(accepted),'review':sum(r['status']=='REVIEW' for r in reports),
        'unmatched':sum(r['status']=='UNMATCHED' for r in reports),'stock_added':float(sum((r['delivered'] for r in accepted),Decimal(0))),
        'quantity_rule':'stock = existing stock + Delivered Qnty; Count of Pack is not used',
        'source_sha256':digest(product),'extract_sha256':batch,'output_sha256':digest(target),'changes':list(changes)}
    (out/'Run_Summary.json').write_text(json.dumps(summary,indent=2))
    return summary

if __name__=='__main__':
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('product');parser.add_argument('farmer');parser.add_argument('--out',required=True);parser.add_argument('--config')
    args=parser.parse_args()
    try:
        config=json.loads(Path(args.config).read_text()) if args.config else {}
        print(json.dumps(execute(args.product,args.farmer,args.out,config),indent=2))
    except (ValueError,OSError,zipfile.BadZipFile,KeyError) as exc:parser.exit(1,f'Update failed: {exc}\n')
