"""Conservative SKU matching and catalogue updates. Python 3.10+; openpyxl required."""
from __future__ import annotations
import argparse, collections, math, re, unicodedata
from difflib import SequenceMatcher
from pathlib import Path
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from zipfile import is_zipfile

AUTO_SCORE = .90
REVIEW_SCORE = .76
MIN_MARGIN = .08
# Explicit linguistic equivalents, not hard-coded SKU mappings.
ALIASES = {'spinach':'palak', 'pudina':'mint', 'phool gobi':'cauliflower',
           'beet root':'beetroot', 'bell pepper':'capsicum', 'panneer':'rose apple'}
UNITS = {'kg':('mass',1000), 'kilogram':('mass',1000), 'g':('mass',1), 'gm':('mass',1),
         'gram':('mass',1), 'grams':('mass',1), 'piece':('piece',1), 'pieces':('piece',1),
         'pc':('piece',1), 'pcs':('piece',1), 'bundle':('bundle',1), 'bundles':('bundle',1),
         'ml':('volume',1), 'ltr':('volume',1000), 'liter':('volume',1000), 'litre':('volume',1000)}
PROCESSED = {'drink','juice','pickle','powder','oil','soap','flour','seed','seeds','sprouts','candy','hair','subscribe'}

def text(v): return '' if v is None else str(v).strip()
def num(v):
    if isinstance(v,bool) or v is None or text(v)=='': return None
    try:
        n=float(text(v).replace(',',''))
        return n if math.isfinite(n) and n>=0 else None
    except (ValueError,TypeError): return None

def norm(v):
    v=unicodedata.normalize('NFKC',text(v)).casefold()
    v=re.sub(r'\b\d+(?:\.\d+)?\s*(?:kg|gm|g|pc|pcs|piece|pieces|ml|ltr)\b',' ',v)
    v=re.sub(r'\b(?:natural|naturally|grown|fresh|organic)\b',' ',v)
    v=' '.join(re.findall(r'[^\W\d_]+',v,flags=re.UNICODE))
    for a,b in ALIASES.items(): v=re.sub(r'\b'+re.escape(a)+r'\b',b,v)
    return ' '.join(v.split())

def forms(v):
    # Keep meaningful words; slash names are alternative names, parentheses can be descriptions.
    raw=text(v); base=re.split(r'\s+-\s+',raw,maxsplit=1)[0]
    primary=re.sub(r'\([^)]*\)',' ',base)
    out={norm(base),norm(primary)}
    out.update(norm(x) for x in primary.split('/'))
    return {x for x in out if x}

def similarity(a,b):
    x,y=set(a.split()),set(b.split())
    if x==y: return 1.0
    # Shared generic words (e.g. leaves) must not make Mint Leaves match Mango Leaves.
    generic={'leaf','leaves','green','red','yellow','fruit','vegetable','whole','small','large'}
    dx,dy=x-generic,y-generic
    if dx and dy and not any(SequenceMatcher(None,u,v).ratio()>=.80 for u in dx for v in dy): return 0.0
    return SequenceMatcher(None,' '.join(sorted(x)),' '.join(sorted(y))).ratio()

def unit_size(q,u):
    q=num(q); unit=UNITS.get(text(u).lower())
    return (unit[0],q*unit[1]) if unit and q is not None and q>0 else None

def package(f,p):
    a=unit_size(f['Pack Size'],f['Unit']); b=unit_size(p['quantity'],p['unit'])
    if not a or not b: return 'unknown'
    if a[0]==b[0] and math.isclose(a[1],b[1],rel_tol=1e-8): return 'exact'
    # A piece can have a documented approximate weight range in the child SKU.
    if a[0]=='mass' and b==('piece',1):
        m=re.search(r'(\d+(?:\.\d+)?)\s*[-–]\s*(\d+(?:\.\d+)?)\s*(kg|gm|g)\b',text(p['child_product_name']).lower())
        if m:
            lo=unit_size(m[1],m[3])[1]; hi=unit_size(m[2],m[3])[1]
            if lo<=a[1]<=hi: return 'approximate weight per piece'
    return 'mismatch'

def rows(sheet, required):
    data=list(sheet.iter_rows(values_only=True))
    heads=[text(x) for x in data[0]]
    missing=set(required)-set(heads)
    if missing: raise ValueError('Missing columns: '+', '.join(sorted(missing)))
    if len(set(h for h in heads if h))!=len([h for h in heads if h]): raise ValueError('Duplicate column names')
    return heads,[(i,dict(zip(heads,r))) for i,r in enumerate(data[1:],2) if any(text(x) for x in r)]

def rank(f,products):
    a=norm(f['Product name']); at=set(a.split()); found=[]
    if not a: return []
    for r,p in products:
        names=forms(p['parent_product_name']); full=norm(p['parent_product_name'])
        if not names: continue
        if (set(full.split()) & PROCESSED)-at: continue
        score=max(similarity(a,b) for b in names)
        if score<REVIEW_SCORE: continue
        pack=package(f,p)
        # Category is supporting evidence only: source categories may differ.
        category=text(f['Product Category']).casefold() in {text(p['Category']).casefold(),text(p['Sub-category']).casefold()}
        found.append((score,pack,category,r,p))
    return sorted(found,key=lambda c:(-c[0], not c[2], c[3]))

def decide(f,products):
    if not text(f['Product name']): return 'Data issue',None,[],'Missing product name'
    candidates=rank(f,products)
    good=[c for c in candidates if c[1] in ('exact','approximate weight per piece')]
    if not candidates: return 'Unmatched',None,[], 'No sufficiently similar unprocessed catalogue product'
    if not good: return 'Manual review',None,candidates,'Similar product exists but pack size/unit does not agree'
    top=good[0]
    if top[0]<AUTO_SCORE: return 'Manual review',None,candidates,'Name confidence below automatic threshold'
    if len(good)>1 and top[0]-good[1][0]<MIN_MARGIN: return 'Manual review',None,candidates,'Multiple compatible candidates have close scores'
    if text(top[4]['Status']).casefold()!='enabled': return 'Manual review',None,candidates,'Candidate is not enabled'
    if any(c[0]>top[0]+MIN_MARGIN for c in candidates): return 'Manual review',None,candidates,'Stronger name candidate has incompatible pack'
    return 'Updated',top,candidates,'Normalized name and compatible SKU pack' if top[0]==1 else 'High-confidence fuzzy name and compatible SKU pack'

CAT_FIELDS=['product_id','parent_product_name','child_product_name','item_code','price','mrp_price','stock','quantity','unit','Category','Sub-category','Status']
FARM_FIELDS=['Product name','Product Category','Delivered Qnty','Unit','Pack Size','Count of Pack','Sale Price','MRP']
HEAD=['Farmer row','Farmer product','Category','Delivered quantity','Delivery unit','Pack size','Pack count','New sale price','New MRP','Status','Reason','Catalogue row','Item code','Catalogue product','SKU pack','Name score','Pack check','Old price','Old MRP','Old stock','Stock added','New stock','Candidate details','Notes']

def open_excel(path):
    # The provided .xls files are actually OOXML (.xlsx) ZIP containers.
    # A binary stream bypasses openpyxl's filename-extension check.
    if not is_zipfile(path):
        raise ValueError(f'{path}: expected an XLSX workbook; save legacy XLS files as XLSX first')
    with open(path, 'rb') as stream:
        return load_workbook(stream)

def run(product_path, farmer_path, out_dir):
    out_dir=Path(out_dir); out_dir.mkdir(parents=True,exist_ok=True)
    output=out_dir/'Updated_Product.xlsx'; report=out_dir/'Matching_Report.xlsx'
    if {Path(product_path).resolve(),Path(farmer_path).resolve()} & {output.resolve(),report.resolve()}: raise ValueError('Input and output paths must differ')
    wb=open_excel(product_path); ps=wb['Products']
    fw=open_excel(farmer_path); fs=fw['Product Orders']
    ph,products=rows(ps,CAT_FIELDS); _,farm=rows(fs,FARM_FIELDS)
    decisions=[(i,f,*decide(f,products)) for i,f in farm]
    duplicate=collections.Counter(top[3] for _,_,st,top,_,_ in decisions if top is not None)
    audit=[]
    for i,f,st,top,cands,reason in decisions:
        sale,mrp,delivered=[num(f[k]) for k in ('Sale Price','MRP','Delivered Qnty')]
        notes=[]; old=[None]*3; add=None; newstock=None
        if top is not None:
            score,pack,cat,r,p=top; old=[p[k] for k in ('price','mrp_price','stock')]
            stock=num(p['stock'])
            if duplicate[r]>1: st='Manual review'; reason='Multiple delivery rows target one SKU; confirm duplicates or aggregate manually'
            elif None in (sale,mrp,delivered,stock) or sale>mrp:
                st='Data issue'; reason='Missing/invalid price, MRP, quantity or stock, or sale price exceeds MRP; entire row unchanged'
            if text(f['Unit']).casefold()!=text(p['unit']).casefold(): notes.append('Delivery and catalogue unit labels differ; literal delivered quantity used if updated')
            if pack=='approximate weight per piece': notes.append('Farmer pack falls in catalogue weight range; confirm weight-to-piece stock convention')
            if num(f['Count of Pack']) is not None and delivered!=num(f['Count of Pack']): notes.append('Delivered quantity differs from pack count; no conversion applied')
            if not cat: notes.append('Category differs; product name and pack drive match')
            if st=='Updated':
                add=delivered; newstock=stock+delivered
                for key,val in [('price',sale),('mrp_price',mrp),('stock',newstock)]: ps.cell(row=r,column=ph.index(key)+1).value=val
        else:
            score=pack=r=p=None
        detail=' | '.join(f'row {c[3]}: {text(c[4]["parent_product_name"])} ({text(c[4]["quantity"])} {text(c[4]["unit"])}, score {c[0]:.2f}, {c[1]})' for c in cands[:5])
        audit.append([i,f['Product name'],f['Product Category'],f['Delivered Qnty'],f['Unit'],f['Pack Size'],f['Count of Pack'],f['Sale Price'],f['MRP'],st,reason,r,p['item_code'] if p else None,p['parent_product_name'] if p else None,f'{p["quantity"]} {p["unit"]}' if p else None,score,pack,*old,add,newstock,detail,'; '.join(notes)])
    wb.save(output)
    counts=collections.Counter(a[9] for a in audit)
    rw=Workbook(); rw.remove(rw.active)
    def tab(name,headers,data):
        sh=rw.create_sheet(name); sh.append(headers)
        for record in data:
            sh.append(record)
            # Report text is untrusted source data, not an Excel formula.
            for cell in sh[sh.max_row]:
                if cell.data_type=='f': cell.data_type='s'
        for cell in sh[1]:
            cell.fill=PatternFill('solid',fgColor='17365D')
            cell.font=Font(bold=True,color='FFFFFF')
            cell.alignment=Alignment(wrap_text=True,vertical='center')
        sh.row_dimensions[1].height=30
        sh.freeze_panes='A2'; sh.auto_filter.ref=sh.dimensions
        for j,label in enumerate(headers,1):
            width=45 if label in ('Reason','Candidate details','Notes','Catalogue product') else 26 if label in ('Farmer product','Metric') else 17
            sh.column_dimensions[get_column_letter(j)].width=width
        for row in sh.iter_rows(min_row=2):
            for cell in row: cell.alignment=Alignment(wrap_text=True,vertical='top')
            sh.row_dimensions[row[0].row].height=60 if len(headers)>2 else 30
        if name=='Summary': sh.column_dimensions['A'].width=36; sh.column_dimensions['B'].width=55
        return sh
    tab('Summary',['Metric','Value'],[['Catalogue product rows',len(products)],['Farmer delivery rows',len(farm)],['Updated',counts['Updated']],['Unmatched',counts['Unmatched']],['Manual review',counts['Manual review']],['Data issue',counts['Data issue']],['Stock added (literal quantities)',sum(a[20] or 0 for a in audit)],['Stock rule','Delivered Qnty, not Count of Pack'],['Source product file',Path(product_path).name],['Source farmer file',Path(farmer_path).name]])
    tab('All deliveries',HEAD,audit)
    tab('Unmatched',HEAD,[a for a in audit if a[9]=='Unmatched'])
    tab('Manual review',HEAD,[a for a in audit if a[9] in ('Manual review','Data issue')])
    tab('Unit warnings',HEAD,[a for a in audit if a[9]=='Updated' and a[-1] and ('unit labels' in a[-1] or 'weight range' in a[-1])])
    rw.save(report)
    print(f'Catalogue: {len(products)} products; farmer: {len(farm)} rows; {dict(counts)}')
    return audit

if __name__=='__main__':
    ap=argparse.ArgumentParser(description=__doc__); ap.add_argument('--products',required=True); ap.add_argument('--farmer',required=True); ap.add_argument('--out',default='output'); args=ap.parse_args(); run(args.products,args.farmer,args.out)
