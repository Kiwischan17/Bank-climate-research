"""Kiểm toán dữ liệu nguồn, không ghi đè BCTC. Python 3.11+, openpyxl để khôi phục công thức dùng chung."""
import argparse, csv, hashlib, json, math, re, statistics, zipfile
from collections import Counter, defaultdict
from pathlib import Path
from xml.etree import ElementTree as ET
from openpyxl.formula.translate import Translator

NS='{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
REL='{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
ALIASES={'ACB':'ACB','AGRIBANK':'Agribank|Argibank','BAOVIETBANK':'Bao Viet|BaoVietBank','BID':'BIDV','BVB':'BVB - Viet Capital Bank|VietCapital Bank|BVBank','CTG':'Vietinbank','EIB':'Eximbank','HDB':'HDBank','IVB':'IVB','KLB':'Kien Long Bank|KienLongBank','MBB':'MBbank','NAB':'Nam A|Nam A Bank','OCB':'OCB','PGB':'PG Bank','SHB':'SHB','SHBVN':'SHBVN','SSB':'Seabank','STB':'Sacombank','TCB':'Tech|Techcombank','TPB':'TP Bank','VCB':'Vietcombank','VIB':'VIB','VPB':'VP Bank'}
EXCLUDE={'BVB','PGB','BAOVIETBANK','SHBVN'}
def norm(s): return re.sub(r'\s+','',re.sub(r'\([^)]*\)\s*$','',str(s)).strip()).casefold()
MAP={norm(a):k for k,v in ALIASES.items() for a in [k,*v.split('|')]}
def num(v):
    if isinstance(v,(int,float)) and not isinstance(v,bool) and math.isfinite(v): return float(v)
    if isinstance(v,str) and v.strip().endswith('%'):
        try: return float(v.strip()[:-1])/100
        except ValueError: pass
    return None

def read(path,sheet):
    # Đọc giá trị lưu trong XLSX, không tự tính lại công thức Excel nguồn.
    with zipfile.ZipFile(path) as z:
        strings=[''.join(t.text or '' for t in s.iter(NS+'t')) for s in ET.fromstring(z.read('xl/sharedStrings.xml'))] if 'xl/sharedStrings.xml' in z.namelist() else []
        sh=next(s for s in ET.fromstring(z.read('xl/workbook.xml')).find(NS+'sheets') if s.get('name')==sheet)
        rel=next(r for r in ET.fromstring(z.read('xl/_rels/workbook.xml.rels')) if r.get('Id')==sh.get(REL+'id'))
        target=rel.get('Target'); target=target.lstrip('/') if target.startswith('/') else 'xl/'+target
        sheetdata=ET.fromstring(z.read(target)).find(NS+'sheetData')
        # Công thức shared chỉ chứa biểu thức ở ô chủ; những ô khác có si.
        # Đọc trước toàn bộ ô chủ để không phụ thuộc thứ tự xuất hiện trong XML.
        masters={}
        for c in sheetdata.iter(NS+'c'):
            f=c.find(NS+'f')
            if f is not None and f.get('t')=='shared' and f.text:
                si=f.get('si')
                if si is None: raise ValueError(f'{sheet}!{c.get("r")}: shared formula thiếu si')
                masters[si]=(c.get('r'),'='+f.text)
        for row in sheetdata:
            d={}
            for c in row:
                v=c.find(NS+'v'); v=v.text if v is not None else None; typ=c.get('t')
                if typ=='s' and v is not None: v=strings[int(v)]
                elif typ=='inlineStr': v=''.join(t.text or '' for t in c.iter(NS+'t'))
                elif v is not None and typ not in ('str','e','b'):
                    try: v=float(v)
                    except ValueError: pass
                col=re.sub(r'\d','',c.get('r')); d[col]=v
                f=c.find(NS+'f')
                if f is not None:
                    addr=c.get('r')
                    if f.text:
                        formula='='+f.text
                    elif f.get('t')=='shared':
                        si=f.get('si')
                        if si not in masters:
                            raise ValueError(f'{sheet}!{addr}: không tìm được ô chủ của shared formula si={si}')
                        origin,expression=masters[si]
                        formula=Translator(expression,origin=origin).translate_formula(addr)
                    elif f.get('t')=='dataTable':
                        # Data table không có biểu thức độc lập; không tạo công thức giả "=".
                        formula=f'[Công thức bảng dữ liệu Excel; {dict(f.attrib)}]'
                    else:
                        raise ValueError(f'{sheet}!{addr}: công thức không có biểu thức')
                    # Bỏ tiền tố tương thích của riêng hàm STDEV.S khi trình bày văn bản.
                    # Không sửa workbook nguồn hoặc giá trị đã lưu.
                    d[col+'_formula']=formula.replace('_xlfn.STDEV.S(', 'STDEV.S(')
            yield int(row.get('r')),d

def key(d):
    b=MAP.get(norm(d.get('A'))); y=d.get('B')
    try: yy=float(y); y=int(yy) if yy.is_integer() and 1900<=yy<=2100 else None
    except (ValueError,TypeError): y=None
    return b,y

def ratio(a,b): return a/b if a is not None and b is not None and b>0 else None

def run(finance,branches,macrofile,out):
    out.mkdir(parents=True,exist_ok=True); logs=[]; fin={}; groups=defaultdict(list); br=[]
    def flag(b,y,source,issue,old=None,calc=None): logs.append(dict(Bank_ID=b,Year=y,Source=source,Issue=issue,Original=old,Calculated=calc,In_Sample_19=int(b not in EXCLUDE) if b else None))
    print('[01/06] Đọc BCTC, kiểm tra mã và dòng trùng',flush=True)
    base={'NPL':'C','LDR':'D','Z':'E','LLP':'J','CG':'K'}
    maps={'Sheet2':dict(ROA='P',CAP='R',Assets='U',Provision='V',Loans='W',Liabilities='X',Deposits='Y',Equity='Z',Profit='AA',CPI='AB',GDPG='AC',SD='AD'),'Tổng hợp':dict(ROA='M',CAP='O',Assets='R',Provision='S',Loans='T',Liabilities='U',Deposits='V',Equity='W',Profit='X',CPI='Y',GDPG='Z',SD='AA')}
    money=['Assets','Provision','Loans','Liabilities','Deposits','Equity','Profit']
    for sheet in ['Sheet2','Tổng hợp','Sheet1']:
        seen=set()
        for i,d in read(finance,sheet):
            if i==1 or not d.get('A'): continue
            b,y=key(d); src=f'{sheet}!{i}'
            if b is None or y is None: flag(b,y,src,'Khóa không nhận diện',d.get('A')); continue
            k=(b,y)
            if k in seen: flag(b,y,src,'Trùng khóa trong trang nguồn'); continue
            seen.add(k)
            if sheet=='Sheet1' or (sheet=='Tổng hợp' and (y!=2024 or k in fin)): continue
            r=dict(Bank_ID=b,Year=y,Source=src,Bank_Name_original=d['A'],In_Sample_19=int(b not in EXCLUDE))
            for name,col in {**base,**maps[sheet]}.items(): r[name+'_original']=d.get(col)
            r['SD_formula_original']=d.get(maps[sheet]['SD']+'_formula'); r['LLP_formula_original']=d.get('J_formula')
            for name in money: r[name]=num(r[name+'_original']) if sheet=='Sheet2' else None
            if sheet=='Tổng hợp': flag(b,y,src,'Đơn vị tiền tệ bổ sung 2024 chưa xác minh; giữ nguyên giá trị gốc')
            fin[k]=r
    print('[02/06] Đọc chi nhánh và đối chiếu khóa',flush=True)
    for i,d in read(branches,'CHI NHÁNH (CHÍNH)'):
        if i==1 or not d.get('A'): continue
        b,y=key(d)
        if b is None or y is None: flag(b,y,f'Chi nhánh!{i}','Khóa không nhận diện',d.get('A')); continue
        r=dict(Bank_ID=b,Year=y,Region=d.get('C'),Count=num(d.get('D')),Weight=num(d.get('E')),Total=num(d.get('F')),Source_Row=i,Source=d.get('H'),Method=d.get('G'),Confidence=d.get('J'),In_Sample_19=int(b not in EXCLUDE))
        groups[b,y].append(r); br.append(r)
    print('[03/06] Kiểm tra số học và tính lại chỉ tiêu ứng viên',flush=True)
    for (b,y),r in fin.items():
        a,l,e,p,lo,de,pr=[r[k] for k in ['Assets','Liabilities','Equity','Profit','Loans','Deposits','Provision']]; src=r['Source']
        gap=a-l-e if None not in (a,l,e) else None; roa=ratio(p,a); cap=ratio(e,a)
        r.update(Balance_Gap=gap,ROA_calc=roa,CAP_calc=cap,LLP_candidate=ratio(pr,lo),SIZE=math.log(a) if a is not None and a>0 else None,LDR_calc=ratio(lo,de))
        if gap is not None and a>0 and abs(gap)>max(2,.001*a): flag(b,y,src,'Lệch phương trình kế toán',gap,0)
        original=num(r['ROA_original'])
        if original is not None and roa is not None and abs(original-roa)>.005: flag(b,y,src,'ROA lệch > 0,5 điểm phần trăm',original,roa)
        if pr is not None: flag(b,y,src,'Xác minh tử số LLP là chi phí trong kỳ',r['LLP_original'],r['LLP_candidate'])
        for name in money:
            if r[name] is None: flag(b,y,src,'Thiếu hoặc chưa xác minh '+name,r[name+'_original'])
    print('[04/06] Tính lnZ-score trượt 3 năm và đối chiếu vĩ mô',flush=True)
    for (b,y),r in fin.items():
        h=[fin.get((b,t),{}).get('ROA_calc') for t in [y-2,y-1,y]]; cap=r['CAP_calc']; sd=statistics.stdev(h) if None not in h else None
        z=ratio(h[-1]+cap,sd) if h[-1] is not None and cap is not None else None
        gr=ratio(r['Loans'],fin.get((b,y-1),{}).get('Loans'))
        r.update(ROA_t_2=h[0],ROA_t_1=h[1],ROA_t=h[2],SD_ROA_3Y=sd,Z_score_3Y=z,lnZ_score=math.log(z) if z is not None and z>0 else None,CG_calc=gr-1 if gr is not None else None)
        if r['lnZ_score'] is None: flag(b,y,r['Source'],'Chưa tính được lnZ trượt 3 năm')
    with open(macrofile,encoding='utf-8-sig') as f: macro={int(r['Year']):{k:float(r[k]) for k in ('GDPG','CPI')} for r in csv.DictReader(f)}
    mr=[]
    for y,m in sorted(macro.items()):
        d=dict(Year=y,**m)
        for col in ('GDPG','CPI'):
            vals=sorted({num(r[col+'_original']) for (b,t),r in fin.items() if t==y and num(r[col+'_original']) is not None})
            d[col+'_original_values']='; '.join(map(str,vals)); d[col+'_delta_pp']=(m[col]-vals[0])*100 if len(vals)==1 else None
        mr.append(d)
    print('[05/06] Đánh giá mẫu 23 ngân hàng và phương án 19 ngân hàng',flush=True)
    panel=[]; keys=[]; banks=sorted({b for b,y in fin})
    for b in banks:
        for y in range(2013,2025):
            k=b,y; g=groups.get(k,[]); counts=[r['Count'] for r in g]
            valid=len(g)==8 and len({r['Region'] for r in g})==8 and all(v is not None and v>=0 and v.is_integer() for v in counts)
            if valid:
                s=sum(counts); valid=s>0 and all(r['Total'] is not None and abs(r['Total']-s)<1e-6 and r['Weight'] is not None and abs(r['Weight']-r['Count']/s)<1e-6 for r in g)
            if not g: flag(b,y,'Khóa ghép','Thiếu dòng chi nhánh')
            elif not valid: flag(b,y,'Khóa ghép','Chi nhánh thiếu số hoặc tổng/tỷ trọng chưa hợp lệ')
            if k not in fin: flag(b,y,'Khóa ghép','Thiếu dòng tài chính')
            kr=dict(Bank_ID=b,Year=y,In_Sample_19=int(b not in EXCLUDE),Finance_present=int(k in fin),Branch_present=int(bool(g)),Branch_complete=int(valid),Region_rows=len(g))
            keys.append(kr); panel.append({**kr,**fin.get(k,{}),**macro.get(y,{})})
    print('[06/06] Xuất bảng và báo cáo kiểm toán',flush=True)
    summary=[]
    for scope,rows in [('23 ngân hàng',keys),('19 ngân hàng (dự kiến)',[k for k in keys if k['In_Sample_19']])]:
        ks={(r['Bank_ID'],r['Year']) for r in rows}
        summary.append(dict(Scope=scope,Banks=len({b for b,y in ks}),Panel_rows=len(rows),Finance=sum(r['Finance_present'] for r in rows),Branches=sum(r['Branch_present'] for r in rows),Matched=sum(r['Finance_present']*r['Branch_present'] for r in rows),Matched_complete=sum(r['Finance_present']*r['Branch_complete'] for r in rows),lnZ_available=sum(r.get('lnZ_score') is not None for r in panel if (r['Bank_ID'],r['Year']) in ks),lnZ_and_branches=sum(r.get('lnZ_score') is not None and r['Branch_complete'] for r in panel if (r['Bank_ID'],r['Year']) in ks)))
    tables={'summary':summary,'bank_id':[dict(Bank_ID=b,In_Sample_19=int(b not in EXCLUDE),Aliases=ALIASES[b]) for b in banks],'panel_all':panel,'panel_19':[r for r in panel if r['In_Sample_19']],'macro':mr,'key_audit':keys,'audit_log':logs,'branches':br}
    for name,rows in tables.items():
        fields=list(dict.fromkeys(k for r in rows for k in r))
        with (out/(name+'.csv')).open('w',encoding='utf-8-sig',newline='') as f:
            w=csv.DictWriter(f,fieldnames=fields); w.writeheader(); w.writerows(rows)
    report={'summary':summary,'issues':dict(Counter(r['Issue'] for r in logs)),'sha256':{p.name:hashlib.sha256(p.read_bytes()).hexdigest() for p in (finance,branches,macrofile)}}
    (out/'manifest.json').write_text(json.dumps(report,ensure_ascii=False,indent=2),encoding='utf-8'); print(json.dumps(report,ensure_ascii=False,indent=2),flush=True)
    return tables

if __name__=='__main__':
    ap=argparse.ArgumentParser(); ap.add_argument('--finance',type=Path,required=True); ap.add_argument('--branches',type=Path,required=True); ap.add_argument('--macro',type=Path,required=True); ap.add_argument('--out',type=Path,required=True); a=ap.parse_args(); run(a.finance,a.branches,a.macro,a.out)
