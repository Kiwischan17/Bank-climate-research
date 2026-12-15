"""Các giai đoạn xuất dữ liệu nghiên cứu. Chạy tuần tự; không sửa workbook nguồn."""
import argparse, csv, json, math, re, shutil, statistics
from collections import Counter, defaultdict
from pathlib import Path
from audit_source import ALIASES, EXCLUDE, key, read, run
from build_tracker import build

BANKS=sorted(set(ALIASES)-EXCLUDE)
YEARS=range(2013,2025)
STAGES=['01_Chuan_hoa','02_Ghep_du_lieu_goc','03_Khuyet_tat','04_Kiem_toan','05_Theo_doi','06_Tien_xu_ly']
FIN_MAP={
 'Sheet2':dict(zip(['C','D','E','F','G','H','I','J','K','L','M','N','O','P','Q','R','S','T','U','V','W','X','Y','Z','AA','AB','AC','AD','AE','AF','AG'],['NPL','LDR','Z','SIZE','Big4','Bank_Age','Leverage','LLP','CG','CAR','NIM','CIR','ROE','ROA','DEPTA','CAP','Equity_Loans','Loans_Assets','Assets','Provision','Loans','Liabilities','Deposits','Equity','Profit','CPI','GDPG','SD','Operating_Expense','Total_Income','P_E'])),
 'Tổng hợp':dict(zip(['C','D','E','F','G','H','I','J','K','L','M','N','O','P','Q','R','S','T','U','V','W','X','Y','Z','AA','AB'],['NPL','LDR','Z','SIZE','Big4','Bank_Age','Leverage','LLP','CG','ROE','ROA','DEPTA','CAP','Equity_Loans','Loans_Assets','Assets','Provision','Loans','Liabilities','Deposits','Equity','Profit','CPI','GDPG','SD','Exchange']))}
BR_MAP=dict(C='Region',D='Count',E='Weight',F='Total',G='Method',H='URL_source',J='Confidence')
MONEY=['Assets','Provision','Loans','Liabilities','Deposits','Equity','Profit']
CORE=['NPL','LDR','Z','LLP','CG','ROA','CAP',*MONEY,'CPI','GDPG','SD']
META=['Bank_ID','Year','Bank_Name_original','Year_original','Source','Source_Row']
def readcsv(p):
    with p.open(encoding='utf-8-sig',newline='') as f: return list(csv.DictReader(f))
def writecsv(p, rows, fields=None):
    p.parent.mkdir(parents=True,exist_ok=True)
    fields=fields or list(dict.fromkeys(k for r in rows for k in r))
    with p.open('w',encoding='utf-8-sig',newline='') as f:
        w=csv.DictWriter(f,fieldnames=fields); w.writeheader(); w.writerows(rows)
def note(p,s):
    p.parent.mkdir(parents=True,exist_ok=True); p.write_text(s.strip()+'\n',encoding='utf-8')
def num(x):
    if x in ('',None): return None
    try:
        v=float(x[:-1])/100 if isinstance(x,str) and x.endswith('%') else float(x)
        return v if math.isfinite(v) else None
    except (ValueError,TypeError): return None
def stage(root,i):
    p=root/STAGES[i-1]; p.mkdir(parents=True,exist_ok=True); return p
def read_normalized(p,filename):
    return readcsv(p/filename)
def finance_fields(sheet,header):
    # Sheet1 không dùng ghép; giữ các cột theo địa chỉ để tránh giả định về bố cục.
    mapping=FIN_MAP.get(sheet,{})
    return {c:mapping.get(c,'Cot_'+c+'_'+str(v or '').strip()) for c,v in header.items() if re.fullmatch('[A-Z]+',c) and c not in ['A','B']}
def standardize(root,finance,branches,macro):
    out=stage(root,1); rejected=[]; formulas=[]; headers=[]; names=set()
    specs=[(finance,'Sheet2','finance_sheet2.csv'),(finance,'Tổng hợp','finance_tong_hop.csv'),(finance,'Sheet1','finance_sheet1.csv'),(branches,'CHI NHÁNH (CHÍNH)','branches_standardized.csv')]
    for path,sheet,filename in specs:
        rr=list(read(path,sheet)); header=rr[0][1]
        cols=sorted({c for _,d in rr for c in d if re.fullmatch('[A-Z]+',c)}-{'A','B'},key=lambda c:(len(c),c))
        mapping=finance_fields(sheet,{c:header.get(c) for c in cols}) if path==finance else {c:BR_MAP.get(c,'Cot_'+c+'_'+str(header.get(c) or '').strip()) for c in cols}
        # Địa chỉ gốc và tiêu đề vẫn được lưu để kiểm chứng ánh xạ.
        for c,n in mapping.items(): headers.append(dict(File=path.name,Sheet=sheet,Excel_Column=c,Header_original=header.get(c),Field=n))
        result=[]
        for i,d in rr:
            if i==1 or not d.get('A'): continue
            b,y=key(d); src=f'{sheet}!{i}'
            if b not in BANKS or y not in YEARS:
                rejected.append(dict(File=path.name,Source=src,Bank_Name_original=d.get('A'),Year_original=d.get('B'),Bank_ID=b,Year=y,Reason='Ngoài mẫu 19' if b in EXCLUDE else 'Khóa không nhận diện / năm ngoài phạm vi'))
                continue
            names.add((b,str(d.get('A'))))
            result.append(dict(Bank_ID=b,Year=y,Bank_Name_original=d.get('A'),Year_original=d.get('B'),Source=src,Source_Row=i,**{n:d.get(c) for c,n in mapping.items()}))
            for c,n in mapping.items():
                if c+'_formula' in d: formulas.append(dict(Bank_ID=b,Year=y,Source=src,Excel_Cell=c+str(i),Field=n,Formula=d[c+'_formula']))
        writecsv(out/filename,result,META+list(mapping.values()))
        print(f'  {filename}: {len(result)} dòng',flush=True)
    writecsv(out/'bank_id.csv',[dict(Bank_ID=b,Aliases=ALIASES[b],Names_observed=' | '.join(sorted(n for k,n in names if k==b))) for b in BANKS])
    writecsv(out/'column_dictionary.csv',headers)
    writecsv(out/'source_formulas.csv',formulas,['Bank_ID','Year','Source','Excel_Cell','Field','Formula'])
    writecsv(out/'excluded_or_invalid_keys.csv',rejected,['File','Source','Bank_Name_original','Year_original','Bank_ID','Year','Reason'])
    shutil.copyfile(macro,out/'macro_reference.csv')
    note(out/'README.md',"""# 01. Chuẩn hóa khóa dữ liệu
Phạm vi gồm 19 ngân hàng, giai đoạn 2013–2024. Mã ngân hàng và năm được đồng nhất; các giá trị nguồn được đọc từ giá trị lưu trong Excel, không tính lại công thức. Sheet1, Sheet2 và Tổng hợp được giữ riêng, kể cả dòng trùng; bảng công thức và từ điển cột lưu địa chỉ gốc. Những dòng ngoài mẫu hoặc khóa không hợp lệ được ghi riêng, không xóa workbook gốc. macro_reference.csv là dữ liệu tham chiếu, không thay thế CPI/GDPG gốc.
- bank_id.csv: danh mục mã và tên quan sát được.
- finance_*.csv, branches_standardized.csv: nguồn sau chuẩn hóa khóa.
- column_dictionary.csv, source_formulas.csv: căn cứ truy xuất.
- excluded_or_invalid_keys.csv: dòng không đưa vào mẫu.
""")
def merge(root):
    a=stage(root,1); out=stage(root,2)
    primary=read_normalized(a,'finance_sheet2.csv'); extra=read_normalized(a,'finance_tong_hop.csv'); branches=read_normalized(a,'branches_standardized.csv')
    macro={r['Year']:r for r in readcsv(a/'macro_reference.csv')}
    f={}; selection=[]; grouped=defaultdict(list)
    for table,records in [('Sheet2',primary),('Tổng hợp',extra),('Sheet1',read_normalized(a,'finance_sheet1.csv'))]:
        for r in records:
            k=r['Bank_ID'],r['Year']
            use=table=='Sheet2' and k not in f or table=='Tổng hợp' and r['Year']=='2024' and k not in f
            if use: f[k]=r
            selection.append(dict(Bank_ID=k[0],Year=k[1],Source=r['Source'],Selected=int(use),Reason='Nguồn chính / bổ sung 2024' if use else 'Nguồn phụ hoặc khóa đã có'))
    for r in branches: grouped[r['Bank_ID'],r['Year']].append(r)
    # Dạng rộng dùng đúng tên vùng trong nguồn, không tự đồng nhất tên vùng.
    regions=sorted({r.get('Region','') for r in branches if r.get('Region')})
    fields=list(dict.fromkeys(k for r in primary+extra for k in r if k not in META))
    output=[]; coverage=[]; region_map=[]
    for i,region in enumerate(regions,1):
        region_map.append(dict(Region_ID=f'R{i:02d}',Region_original=region))
    for bank in BANKS:
        for y in YEARS:
            k=bank,str(y); fr=f.get(k,{}); g=grouped.get(k,[]); byreg=defaultdict(list)
            for r in g: byreg[r.get('Region')].append(r)
            row=dict(Bank_ID=bank,Year=y,Finance_present=int(bool(fr)),Branch_present=int(bool(g)),Region_rows=len(g),Finance_Source=fr.get('Source'),Bank_Name_original=fr.get('Bank_Name_original'))
            row.update({n+'_original':fr.get(n) for n in fields})
            row.update({n+'_reference':macro.get(str(y),{}).get(n) for n in ('GDPG','CPI')})
            for m in region_map:
                matches=byreg[m['Region_original']]
                for v in ('Count','Weight','Total','Source','URL_source'):
                    row['BR_'+m['Region_ID']+'_'+v]=matches[0].get(v) if len(matches)==1 else None
            output.append(row)
            coverage.append({k:row[k] for k in ('Bank_ID','Year','Finance_present','Branch_present','Region_rows','Finance_Source')})
    assert len(output)==len({(r['Bank_ID'],r['Year']) for r in output})==len(BANKS)*len(YEARS)
    writecsv(out/'panel_raw_19.csv',output)
    writecsv(out/'finance_selected.csv',list(f.values()))
    writecsv(out/'branch_long_19.csv',branches)
    writecsv(out/'region_dictionary.csv',region_map)
    writecsv(out/'source_selection.csv',selection)
    writecsv(out/'key_coverage.csv',coverage)
    print('  panel_raw_19.csv: '+str(len(output))+' dòng; '+str(len(regions))+' tên vùng nguyên gốc',flush=True)
    note(out/'README.md',"""# 02. Ghép dữ liệu gốc
panel_raw_19.csv có một dòng cho mỗi Bank_ID–Year trên lưới 19 × 12. Sheet2 là nguồn tài chính chính; Tổng hợp chỉ bổ sung khóa 2024 chưa có, Sheet1 dùng đối chiếu. Chưa sửa giá trị, chưa điền thiếu, chưa tính ROA hay lnZ mới. Dữ liệu vĩ mô gốc và tham chiếu được giữ ở cột riêng.
Chi nhánh được ghép theo tên vùng nguyên văn và trình bày dạng rộng (BR_Rxx_Count, Weight, Total, Source, URL_source); region_dictionary.csv giải nghĩa Rxx. Nếu một vùng trùng khóa, cột rộng để trống thay vì chọn tùy ý; branch_long_19.csv giữ tất cả dòng. Tên vùng khác nhau không tự gộp; số tên vùng trong toàn bộ dữ liệu có thể lớn hơn tám. Tổng và tỷ trọng nguồn chưa được tính lại.
finance_selected.csv và source_selection.csv giúp truy xuất chính xác dòng tài chính được chọn. key_coverage.csv ghi nhận có/không có dòng nguồn; chưa phải kết luận chất lượng.
""")
def quality(root):
    a=stage(root,1); m=stage(root,2); out=stage(root,3)
    panel=readcsv(m/'panel_raw_19.csv'); br=readcsv(m/'branch_long_19.csv')
    defects=[]; outliers=[]; g=defaultdict(list)
    def flag(b,y,src,category,field,value,detail):
        defects.append(dict(Bank_ID=b,Year=y,Source=src,Category=category,Field=field,Value=value,Detail=detail))
    for r in br: g[r['Bank_ID'],r['Year']].append(r)
    for filename in ['finance_sheet2.csv','finance_tong_hop.csv','finance_sheet1.csv','branches_standardized.csv']:
        rr=readcsv(a/filename); counts=Counter((r['Bank_ID'],r['Year'],r.get('Region','')) for r in rr)
        for r in rr:
            k=(r['Bank_ID'],r['Year'],r.get('Region',''))
            if counts[k]>1: flag(k[0],k[1],r['Source'],'Trùng khóa','Bank_ID–Year'+('–Region' if 'Region' in r else ''),counts[k],filename)
    for r in panel:
        b,y,src=r['Bank_ID'],r['Year'],r['Finance_Source']
        if r['Finance_present']=='0': flag(b,y,'','Thiếu dòng','Tài chính',None,'Không có khóa trong nguồn được chọn')
        else:
            for n in CORE:
                v=r.get(n+'_original','')
                if v=='': flag(b,y,src,'Thiếu giá trị',n,v,'Ô trống trong dòng nguồn')
                elif num(v) is None: flag(b,y,src,'Định dạng chưa xác định',n,v,'Không đọc được dạng số rõ ràng')
            for n in MONEY:
                v=num(r.get(n+'_original'))
                if v is not None and ((n=='Assets' and v<=0) or (n in ('Loans','Deposits','Liabilities') and v<0)):
                    flag(b,y,src,'Giá trị không hợp lệ',n,v,'Kiểm tra định nghĩa và dấu')
            if src.startswith('Tổng hợp!'): flag(b,y,src,'Đơn vị chưa xác minh','BCTC',None,'Đơn vị năm 2024 chưa đồng nhất; không tự quy đổi')
        gg=g[b,y]
        if not gg: flag(b,y,'','Thiếu dòng','Chi nhánh',None,'Không có dòng vùng')
        else:
            if len(gg)!=8 or len({x.get('Region') for x in gg})!=8: flag(b,y,'','Cấu trúc vùng','Chi nhánh',len(gg),'Cần đúng tám vùng khác nhau mỗi ngân hàng–năm')
            for x in gg:
                for n in ['Count','Weight','Total']:
                    v=x.get(n,''); nv=num(v)
                    if v=='': flag(b,y,x['Source'],'Thiếu giá trị','BR_'+n,v,x.get('Region'))
                    elif nv is None: flag(b,y,x['Source'],'Định dạng chưa xác định','BR_'+n,v,x.get('Region'))
                    elif nv<0 or (n in ('Count','Total') and not nv.is_integer()) or (n=='Weight' and nv>1):
                        flag(b,y,x['Source'],'Giá trị không hợp lệ','BR_'+n,v,x.get('Region'))
    for r in readcsv(a/'excluded_or_invalid_keys.csv'):
        if r['Reason']!='Ngoài mẫu 19': flag(r['Bank_ID'],r['Year'],r['Source'],'Khóa không hợp lệ','Bank_ID–Year',r['Bank_Name_original'],r['Reason'])
    # So sánh các giá trị nguồn có cùng khóa, không mặc định bảng phụ sai.
    f={(r['Bank_ID'],r['Year']):r for r in readcsv(m/'finance_selected.csv')}
    for r in readcsv(a/'finance_tong_hop.csv'):
        k=r['Bank_ID'],r['Year']; main=f.get(k)
        if not main or main['Source']==r['Source']: continue
        for n in CORE:
            x,z=num(main.get(n)),num(r.get(n))
            if x is not None and z is not None and not math.isclose(x,z,rel_tol=1e-7,abs_tol=1e-9):
                flag(k[0],k[1],main['Source']+' | '+r['Source'],'Khác biệt giữa nguồn',n,r.get(n),'Nguồn được chọn: '+str(main.get(n)))
    for y in YEARS:
        yr=[r for r in panel if int(r['Year'])==y and r['Finance_present']=='1']
        for n in ('GDPG','CPI'):
            vals={num(r.get(n+'_original')) for r in yr if num(r.get(n+'_original')) is not None}
            if len(vals)>1:
                for r in yr:
                    if num(r.get(n+'_original')) is not None: flag(r['Bank_ID'],y,r['Finance_Source'],'Không nhất quán trong năm',n,r.get(n+'_original'),'Có nhiều giá trị vĩ mô quốc gia cùng năm')
        # IQR theo lát cắt năm, chỉ là tín hiệu thống kê; loại 2024 chưa xác minh đơn vị.
        for n in ('NPL','LDR','ROA','CAP','LLP','CG','Z','Assets','Loans','Profit'):
            vals=[(r,num(r.get(n+'_original'))) for r in yr if not r['Finance_Source'].startswith('Tổng hợp!')]
            vals=[(r,v) for r,v in vals if v is not None]
            if len(vals)<8: continue
            q1,_,q3=statistics.quantiles([v for r,v in vals],n=4,method='inclusive'); iqr=q3-q1
            if iqr==0: continue
            lo,hi=q1-1.5*iqr,q3+1.5*iqr
            for r,v in vals:
                if v<lo or v>hi: outliers.append(dict(Bank_ID=r['Bank_ID'],Year=y,Source=r['Finance_Source'],Field=n,Value=v,Lower=lo,Upper=hi,Method='IQR 1,5 theo năm; chưa kết luận sai'))
    missing=[]
    for n in CORE:
        field=n+'_original'; available=sum(r.get(field,'')!='' for r in panel)
        missing.append(dict(Field=field,Total=len(panel),Present=available,Missing=len(panel)-available,Missing_pct=(len(panel)-available)/len(panel)*100))
    writecsv(out/'data_defects_19.csv',defects,['Bank_ID','Year','Source','Category','Field','Value','Detail'])
    writecsv(out/'missing_by_field.csv',missing)
    writecsv(out/'outlier_candidates.csv',outliers,['Bank_ID','Year','Source','Field','Value','Lower','Upper','Method'])
    writecsv(out/'defect_summary.csv',[dict(Category=k,Records=v) for k,v in sorted(Counter(d['Category'] for d in defects).items())]+[dict(Category='Ứng viên ngoại lệ IQR (bảng riêng)',Records=len(outliers))])
    print(f'  {len(defects)} ghi nhận khuyết tật; {len(outliers)} ứng viên ngoại lệ',flush=True)
    note(out/'README.md',"""# 03. Kiểm tra khuyết tật dữ liệu
data_defects_19.csv ghi nhận thiếu dòng/ô, khóa trùng, kiểu số, giá trị ngoài miền, đơn vị chưa xác minh, khác biệt giữa nguồn và tính nhất quán vĩ mô. Kiểm tra trùng thực hiện riêng từng trang nguồn, không coi việc cùng ngân hàng–năm xuất hiện ở Sheet2 và Tổng hợp là lỗi trùng. Số ghi nhận có thể lặp theo quan sát.
missing_by_field.csv thống kê độ bao phủ từng trường tài chính gốc trên 228 dòng mục tiêu. outlier_candidates.csv dùng quy tắc 1,5 IQR theo từng năm và từng chỉ tiêu (ít nhất tám giá trị, IQR dương, không đưa dòng 2024 chưa xác minh đơn vị vào). Ngoại lệ có thể là đặc điểm kinh tế thật; không tự loại, thay hay winsorize.
Đây là kiểm tra cấu trúc và tín hiệu chất lượng, chưa phải đối chiếu BCTC công bố.
""")
def audit(root,finance,branches,macro,work):
    out=stage(root,4); work.mkdir(parents=True,exist_ok=True)
    run(finance,branches,macro,work)
    raw=readcsv(stage(root,2)/'panel_raw_19.csv'); p=readcsv(work/'panel_19.csv')
    index={(r['Bank_ID'],r['Year']):r for r in raw}
    assert len(index)==len(p)==228
    # Kiểm chứng engine hiện hữu dùng chính dòng nguồn và các giá trị lõi của bước 02.
    for r in p:
        rr=index[r['Bank_ID'],r['Year']]
        for a,b in [('Source','Finance_Source'),('Finance_present','Finance_present'),('Branch_present','Branch_present')]:
            assert r.get(a,'')==rr.get(b,''),(r['Bank_ID'],r['Year'],a)
        for n in CORE:
            v,w=r.get(n+'_original',''),rr.get(n+'_original','')
            assert v==w,(r['Bank_ID'],r['Year'],n,v,w)
    log=[r for r in readcsv(work/'audit_log.csv') if r['In_Sample_19']=='1']
    writecsv(out/'audit_log_19.csv',log,['Bank_ID','Year','Source','Issue','Original','Calculated','In_Sample_19'])
    writecsv(out/'audit_summary_19.csv',[dict(Issue=k,Records=v) for k,v in sorted(Counter(r['Issue'] for r in log).items())])
    writecsv(out/'summary_19.csv',[r for r in readcsv(work/'summary.csv') if r['Scope'].startswith('19 ')])
    for n in ['panel_19.csv','macro.csv']: shutil.copyfile(work/n,out/n)
    writecsv(out/'key_audit_19.csv',[r for r in readcsv(work/'key_audit.csv') if r['In_Sample_19']=='1'])
    note(out/'manifest.json',json.dumps({'scope':'19 ngân hàng','input_sha256':json.loads((work/'manifest.json').read_text())['sha256'],'audit_issues':dict(Counter(r['Issue'] for r in log)),'raw_core_parity':'passed'},ensure_ascii=False,indent=2))
    note(out/'README.md',"""# 04. Kiểm toán dữ liệu
Chương trình audit_source.py kiểm tra phương trình kế toán, ROA, CAP, LDR, CG, LLP ứng viên, công thức lnZ trượt ba năm, GDPG/CPI tham chiếu và tổng/tỷ trọng chi nhánh. Engine đọc lại hai workbook gốc để bảo toàn phương pháp đã kiểm thử; chương trình xác nhận khóa, dòng nguồn và các giá trị lõi khớp với bảng ghép thô bước 02 trước khi xuất.
panel_19.csv chứa dữ liệu ban đầu và kết quả tính riêng, không phải bảng hồi quy đã làm sạch. audit_log_19.csv chỉ chứa ghi nhận trong mẫu 19; audit_summary_19.csv tổng hợp theo loại vấn đề. macro.csv đối chiếu vĩ mô bằng snapshot đã lưu; bản hiện hữu của engine tổng hợp giá trị nguồn trên 23 ngân hàng, vì vậy macro.csv là bảng đối chiếu vĩ mô chung. key_audit_19.csv ghi nhận độ đầy đủ của nguồn chi nhánh. summary_19.csv và manifest.json lưu kết quả, dấu vân tay nguồn.
Chưa đối chiếu tất cả số liệu với BCTC/BCTN gốc, không tự sửa sai lệch, không mặc định LLP ứng viên là biến chính thức.
""")
    print(f'  {len(log)} ghi nhận kiểm toán trong mẫu 19; kiểm tra khớp bảng thô đạt',flush=True)
def tracker(root,finance,branches,work):
    out=stage(root,5)
    build(work,finance,branches)
    for n in ['Theo_doi_xu_ly_19_ngan_hang.xlsx','tasks_19.csv','audit_19.csv','branches_19.csv']:
        shutil.copyfile(work/n,out/n)
    # Các khuyết tật mới ở bước 03 không tự chuyển thành công việc đã xác minh.
    for n in ['data_defects_19.csv','outlier_candidates.csv']: shutil.copyfile(stage(root,3)/n,out/n)
    note(out/'README.md',"""# 05. Theo dõi và xác minh
Mở Theo_doi_xu_ly_19_ngan_hang.xlsx để xem tiến độ và truy xuất dòng nguồn. Các nhiệm vụ chính được sinh từ nhật ký kiểm toán bước 04; data_defects_19.csv và outlier_candidates.csv là danh sách bổ sung từ bước 03 để nhóm kiểm tra. Chúng chưa được tự động nhập vào danh sách nhiệm vụ Excel vì có thể trùng với Issue đã tồn tại hoặc chỉ là tín hiệu thống kê.
Các liên kết tài liệu bên ngoài là địa chỉ tra cứu, chưa xác minh đến từng trang. Các trường giá trị đã xác minh chỉ lưu hồ sơ, không ghi đè nguồn. Bản theo dõi đã điền có thể đặt tại audit/review.xlsx để bảo toàn tiến độ cho lần chạy sau.
""")
def index(root):
    out=stage(root,6)
    note(out/'README.md',"""# 06. Tiền xử lý — chưa thực hiện
Giai đoạn này được giữ chỗ để phân biệt với kiểm tra khuyết tật và kiểm toán. Chỉ sau khi nhóm xác minh bằng chứng, thống nhất đơn vị và định nghĩa biến mới áp dụng sửa số liệu, bổ sung thiếu, xử lý ngoại lệ có căn cứ và xây dựng panel hồi quy. Chưa xuất panel_processed_19.csv, chưa ghép khí hậu và chưa hồi quy.
""")
    summary=readcsv(stage(root,4)/'summary_19.csv')[0]
    defects=readcsv(stage(root,3)/'defect_summary.csv')
    tasks=readcsv(stage(root,5)/'tasks_19.csv')
    note(root/'00_DOC_TRUOC.md',"""# Kết quả quy trình dữ liệu – 19 ngân hàng
Mẫu làm việc: 19 ngân hàng, 2013–2024. Mỗi bước có README giải thích phương pháp, bảng dữ liệu và kết quả riêng. Các bước 01–05 đã chạy; bước 06 chưa tiền xử lý.

| Giai đoạn | Sản phẩm nên mở trước | Nội dung |
|---|---|---|
| 01 | 01_Chuan_hoa/bank_id.csv | Chuẩn hóa khóa, giữ nguồn |
| 02 | 02_Ghep_du_lieu_goc/panel_raw_19.csv | Bảng ghép thô, một dòng ngân hàng–năm |
| 03 | 03_Khuyet_tat/defect_summary.csv | Khuyết tật, thiếu, trùng và ngoại lệ ứng viên |
| 04 | 04_Kiem_toan/summary_19.csv | Kiểm toán và chỉ tiêu tính lại |
| 05 | 05_Theo_doi/Theo_doi_xu_ly_19_ngan_hang.xlsx | Theo dõi xác minh, liên kết nguồn |
| 06 | 06_Tien_xu_ly/README.md | Chưa thực hiện |

## Kết quả lần chạy
"""+'\n'.join('- '+k+': '+str(v) for k,v in summary.items())+'\n\nSố đầu việc theo dõi: '+str(len(tasks))+'\n\n## Khuyết tật và ngoại lệ ứng viên\n'+'\n'.join('- '+r['Category']+': '+r['Records'] for r in defects)+'\n\nKhông coi số ghi nhận là số lỗi xác định. Không thay đổi workbook nguồn.')
    print((root/'00_DOC_TRUOC.md').read_text(),flush=True)
def main():
    p=argparse.ArgumentParser(); p.add_argument('step',choices=['standardize','merge','quality','audit','tracker','index','all'])
    p.add_argument('--out',type=Path,default=Path('outputs')); p.add_argument('--work',type=Path,default=Path('work/audit'))
    p.add_argument('--finance',type=Path,default=Path('data/raw/finance.xlsx')); p.add_argument('--branches',type=Path,default=Path('data/raw/branches.xlsx')); p.add_argument('--macro',type=Path,default=Path('data/reference/macro.csv'))
    a=p.parse_args()
    actions={'standardize':lambda:standardize(a.out,a.finance,a.branches,a.macro),'merge':lambda:merge(a.out),'quality':lambda:quality(a.out),'audit':lambda:audit(a.out,a.finance,a.branches,a.macro,a.work),'tracker':lambda:tracker(a.out,a.finance,a.branches,a.work),'index':lambda:index(a.out)}
    for s in actions if a.step=='all' else [a.step]: print('=== '+s+' ===',flush=True); actions[s]()
if __name__=='__main__': main()
