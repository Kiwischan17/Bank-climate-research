"""Xuất hồ sơ theo dõi kiểm toán 19 ngân hàng; không tự sửa dữ liệu nguồn."""
import argparse, csv, re
from collections import Counter, defaultdict
from pathlib import Path
from urllib.parse import quote_plus
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.hyperlink import Hyperlink
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from audit_source import read, key

ROOT = Path(__file__).resolve().parents[1]
STATUSES = ['Chưa xử lý','Đang xử lý','Đã xác minh','Không áp dụng']
TASK_SHEETS = ['01_Uu_tien','02_BCTC_2024','03_ROA_lich_su','04_LLP','05_Chi_nhanh_va_trung']
HEAD = ['Task_ID','Mã NH','Năm','Ưu tiên','Nội dung','Vị trí Excel gốc','Cột Excel gốc','Giá trị gốc / sai lệch','Giá trị đối chiếu','Mở dữ liệu gốc','Mở nguồn tra cứu','URL tra cứu','Loại nguồn','Tìm theo năm','Người xử lý','Trạng thái','Giá trị đã xác minh','URL BCTC/BCTN đã xác minh','Trang PDF','Đơn vị','Phạm vi báo cáo','Ghi chú xử lý']
EDIT = HEAD[14:]
MONEY = {'Assets':'Tổng tài sản','Provision':'Dự phòng','Loans':'Dư nợ','Liabilities':'Nợ phải trả','Deposits':'Tiền gửi KH','Equity':'Vốn chủ sở hữu','Profit':'LNST'}
COLS = {'Sheet2':dict(zip(MONEY,['U','V','W','X','Y','Z','AA'])),'Tổng hợp':dict(zip(MONEY,['R','S','T','U','V','W','X']))}
def rows(path):
    with path.open(encoding='utf-8-sig',newline='') as f:
        return list(csv.DictReader(f))
def val(x):
    if x is None or x=='': return None
    try: return float(x)
    except (ValueError,TypeError): return x
def http(x): return isinstance(x,str) and x.startswith(('https://','http://'))
def safe(x):
    # Giá trị đầu vào là dữ liệu, không được thực thi như công thức Excel.
    return "'"+x if isinstance(x,str) and x.startswith(('=','+','-','@')) else x
def put(ws, seq):
    ws.append([safe(x) for x in seq])
def ext(cell,url):
    if http(url):
        cell.hyperlink=url
        cell.font=Font(name='Times New Roman',size=12,color='174A7E',underline='single')
def internal(cell,sheet,row,col='A'):
    cell.hyperlink=Hyperlink(ref=cell.coordinate,location="'"+sheet.replace("'","''")+"'!"+col+str(row),display=str(cell.value))
    cell.font=Font(name='Times New Roman',size=12,color='174A7E',underline='single')
def format_sheet(ws,widths=None,wrap_cols=()):
    ws.freeze_panes='D2' if ws.max_column>=4 else 'A2'
    ws.auto_filter.ref=ws.dimensions
    ws.sheet_view.showGridLines=False
    for c in ws[1]:
        c.font=Font(name='Times New Roman',size=12,bold=True,color='FFFFFF')
        c.fill=PatternFill('solid',fgColor='263D48')
        c.alignment=Alignment(vertical='center',wrap_text=True)
    ws.row_dimensions[1].height=34
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.font=Font(name='Times New Roman',size=12,color='222222')
            c.alignment=Alignment(vertical='center',wrap_text=c.column in wrap_cols)
            if isinstance(c.value,(float,int)): c.number_format='#,##0.########'
            if c.row%2==0: c.fill=PatternFill('solid',fgColor='F3F6F5')
        if wrap_cols: ws.row_dimensions[row[0].row].height=32
    for i in range(1,ws.max_column+1):
        ws.column_dimensions[get_column_letter(i)].width=(widths or {}).get(i,18)
def load_review(path):
    if not path or not path.exists(): return {}
    old=load_workbook(path,read_only=True,data_only=True); result={}
    for name in TASK_SHEETS:
        if name not in old: continue
        it=old[name].values; h=list(next(it)); idx={x:i for i,x in enumerate(h)}
        if 'Task_ID' not in idx: continue
        for row in it:
            tid=row[idx['Task_ID']]
            if tid: result[tid]={k:row[idx[k]] for k in EDIT if k in idx}
    old.close(); return result
def build(out,finance,branches,review=None):
    p=rows(out/'panel_19.csv')
    keys={(r['Bank_ID'],int(r['Year'])):r for r in p}
    banks=sorted({r['Bank_ID'] for r in p})
    assert len(banks)==19 and len(keys)==len(p)==228, 'Mẫu không khớp 19 ngân hàng x 12 năm'
    log=[r for r in rows(out/'audit_log.csv') if r['In_Sample_19']=='1']
    br=[r for r in rows(out/'branches.csv') if r['In_Sample_19']=='1']
    portal={r['Bank_ID']:r for r in rows(ROOT/'sources/portals.csv')}
    annual={(r['Bank_ID'],int(r['Year'])):r for r in rows(ROOT/'sources/year_links.csv')}
    assert set(banks)<=set(portal), 'Thiếu danh mục nguồn cho mẫu'
    portal={b:portal[b] for b in banks}
    annual={k:v for k,v in annual.items() if k[0] in banks}
    refs=defaultdict(list)
    for r in br:
        for u in re.findall(r'https?://[^\s;,<>]+',r.get('Source','') or ''):
            if u not in refs[r['Bank_ID'],int(r['Year'])]: refs[r['Bank_ID'],int(r['Year'])].append(u)
    def source(b,y,branch=False):
        search='https://www.google.com/search?q='+quote_plus(portal[b]['Bank_name']+' '+('báo cáo thường niên mạng lưới chi nhánh' if branch else 'báo cáo tài chính hợp nhất kiểm toán')+' '+str(y))
        if branch and refs[b,y]: return refs[b,y][0],'Nguồn chi nhánh ghi sẵn; chưa xác minh',search
        if (b,y) in annual and not branch:
            r=annual[b,y]; return r['URL'],r['Type']+'; chưa xác minh',search
        u=portal[b]['URL']
        return (u,'Trang công bố; cần chọn năm',search) if u else (search,'Tìm kiếm theo ngân hàng và năm; chưa xác minh',search)
    print('[07/09] Lập danh mục nguồn và sao chép dòng gốc để truy xuất nội bộ',flush=True)
    wb=Workbook(); dash=wb.active; dash.title='00_Tong_quan'
    tasksheets={s:wb.create_sheet(s) for s in TASK_SHEETS}
    data=wb.create_sheet('06_Du_lieu'); sources=wb.create_sheet('07_Danh_muc_nguon'); audit=wb.create_sheet('08_Audit_19')
    raw_idx={}
    # Bản sao giá trị lưu trong file gốc, giữ địa chỉ ô; công thức gốc ghi dạng văn bản riêng trong panel.
    for original,short in [('Sheet2','09_Nguon_Sheet2'),('Tổng hợp','10_Nguon_Tong_hop'),('Sheet1','11_Nguon_Sheet1')]:
        ws=wb.create_sheet(short); allrows=list(read(finance,original))
        cols=sorted({c for _,r in allrows for c in r if re.fullmatch('[A-Z]+',c)},key=lambda x:(len(x),x))
        put(ws,['Dòng gốc']+[c+' | '+str(allrows[0][1].get(c) or '') for c in cols])
        for n,r in allrows:
            if n==1 or key(r)[0] not in banks: continue
            put(ws,[n]+[r.get(c) for c in cols]); raw_idx[f'{original}!{n}']=(short,ws.max_row,{c:get_column_letter(i+2) for i,c in enumerate(cols)})
        format_sheet(ws,{1:12},())
    rawbr=wb.create_sheet('12_Nguon_chi_nhanh')
    bh=list(br[0]); put(rawbr,bh); bidx={}
    for r in br:
        put(rawbr,[val(r[c]) if c in ['Year','Count','Weight','Total','Source_Row'] else r[c] for c in bh])
        bidx.setdefault((r['Bank_ID'],int(r['Year'])),rawbr.max_row)
    format_sheet(rawbr,{3:35,8:55,9:32},())
    for row in rawbr.iter_rows(min_row=2):
        c=row[bh.index('Source')]; u=re.search(r'https?://[^\s;,<>]+',str(c.value or ''))
        if u: ext(c,u.group())
    ph=list(p[0]); put(data,ph); panelidx={}
    for r in p:
        put(data,[val(r[c]) for c in ph]); panelidx[r['Bank_ID'],int(r['Year'])]=data.max_row
    format_sheet(data,{8:22,9:25},())
    for row in data.iter_rows(min_row=2):
        for c in row:
            if ph[c.column-1] in ('ROA_original','CAP_original','ROA_calc','CAP_calc','LLP_candidate','LDR_calc','CG_calc','GDPG','CPI','SD_ROA_3Y','ROA_t','ROA_t_1','ROA_t_2') and isinstance(c.value,(float,int)):
                c.number_format='0.0000%'
    sh=['Mã NH','Năm','Mở nguồn','URL tra cứu','Loại nguồn','Tìm BCTC theo năm','URL chi nhánh ghi sẵn','Tình trạng']
    put(sources,sh)
    for b in banks:
        for y in range(2011,2025):
            u,typ,search=source(b,y)
            put(sources,[b,y,'Mở nguồn',u,typ,'Tìm theo năm', ' | '.join(refs[b,y]),'Chưa xác minh tài liệu'])
    format_sheet(sources,{1:14,2:10,3:20,4:62,5:42,6:22,7:65,8:28},(4,5,7))
    for row in sources.iter_rows(min_row=2):
        ext(row[2],row[3].value); ext(row[5],source(row[0].value,row[1].value)[2])
        if refs[row[0].value,row[1].value]: ext(row[6],refs[row[0].value,row[1].value][0])
    print('[08/09] Tạo đầu việc, nguồn tra cứu và trường theo dõi tiến độ',flush=True)
    prior=load_review(review); tasks=defaultdict(list); taskids=set()
    def task(sheet,b,y,kind,priority,detail,src='',cols='',old=None,new=None,branch=False):
        tid=f'{kind}:{b}:{y}'
        if tid in taskids: return
        taskids.add(tid)
        u,typ,search=source(b,y,branch)
        d=dict(zip(HEAD,[tid,b,y,priority,detail,src,cols,old,new,'Mở dữ liệu', 'Mở nguồn',u,typ,'Tìm theo năm',None,'Chưa xử lý',None,None,None,None,None,None]))
        d.update({k:v for k,v in prior.get(tid,{}).items() if k in EDIT and v is not None})
        if d['Trạng thái'] not in STATUSES: d['Trạng thái']='Chưa xử lý'
        tasks[sheet].append(d)
    for r in log:
        b,y=r['Bank_ID'],int(r['Year']); issue=r['Issue']; src=r['Source']; sh=src.split('!')[0]
        if issue=='Lệch phương trình kế toán':
            task('01_Uu_tien',b,y,'BAL','1 - Cao','Đối chiếu tổng tài sản, nợ phải trả và vốn chủ; không ép cân bằng.',src,', '.join(COLS.get(sh,COLS['Sheet2'])[k] for k in ['Assets','Liabilities','Equity']),val(r['Original']),val(r['Calculated']))
        elif issue.startswith('ROA lệch'):
            task('01_Uu_tien',b,y,'ROA','1 - Cao','Xác minh LNST, tài sản và ROA (cuối kỳ/bình quân).',src,'P, U, AA' if sh=='Sheet2' else 'M, R, X',val(r['Original']),val(r['Calculated']))
        elif issue.startswith('Xác minh tử số LLP'):
            task('04_LLP',b,y,'LLP','2 - Phương pháp','Xác nhận dự phòng là chi phí trong kỳ; kiểm tra dư nợ.',src,'J, V, W' if sh=='Sheet2' else 'J, S, T',val(r['Original']),val(r['Calculated']))
        elif issue=='Trùng khóa trong trang nguồn':
            task('05_Chi_nhanh_va_trung',b,y,'DUP','3 - Kiểm tra','Đối chiếu hai dòng cùng mã/năm; không nhân dòng.',src,'A, B')
        elif issue in ['Thiếu dòng chi nhánh','Chi nhánh thiếu số hoặc tổng/tỷ trọng chưa hợp lệ']:
            task('05_Chi_nhanh_va_trung',b,y,'BR','3 - Bổ sung','Xác minh số điểm giao dịch theo tám vùng, tổng và tỷ trọng.',src,'A–H',branch=True)
    for b in banks:
        r=keys[b,2024]; src=r.get('Source','')
        if r.get('Finance_present')!='1' or any(not r.get(k) for k in MONEY):
            task('02_BCTC_2024',b,2024,'FIN24','3 - Bổ sung','Bổ sung/xác minh 7 chỉ tiêu BCTC, NPL và đơn vị; sử dụng báo cáo hợp nhất kiểm toán nếu có.',src,'R–X' if src.startswith('Tổng hợp!') else '',r.get('Assets_original'))
        for y in [2011,2012]:
            task('03_ROA_lich_su',b,y,'HIST','3 - Bổ sung','Thu thập LNST và tài sản cuối kỳ để tính ROA lịch sử; ghi rõ đơn vị.', '', '')
    for name,ws in tasksheets.items():
        put(ws,HEAD)
        for d in sorted(tasks[name],key=lambda r:(r['Ưu tiên'],r['Mã NH'],r['Năm'],r['Task_ID'])):
            put(ws,[d[k] for k in HEAD])
        format_sheet(ws,{1:25,2:13,3:10,4:20,5:55,6:25,7:20,8:23,9:23,10:19,11:19,12:57,13:40,14:20,15:20,16:20,17:30,18:55,19:13,20:15,21:26,22:45},(5,6,7,12,13,17,18,21,22))
        if ws.max_row>1:
            dv=DataValidation(type='list',formula1='"'+','.join(STATUSES)+'"',allow_blank=False)
            dv.error='Chọn một trạng thái trong danh sách.'; dv.showErrorMessage=True; ws.add_data_validation(dv); dv.add('P2:P'+str(ws.max_row))
            for status,color in [('Đã xác minh','DCECE0'),('Đang xử lý','FFF0D2'),('Không áp dụng','E8E8E8')]:
                ws.conditional_formatting.add('P2:P'+str(ws.max_row),FormulaRule(formula=['$P2="'+status+'"'],fill=PatternFill('solid',fgColor=color)))
        for row in ws.iter_rows(min_row=2):
            b,y=row[1].value,row[2].value; tid=row[0].value; src=row[5].value
            for c in row[14:]: c.fill=PatternFill('solid',fgColor='EDF4F1')
            if src in raw_idx:
                sn,n,cm=raw_idx[src]; first=str(row[6].value or '').split(',')[0].strip(); internal(row[9],sn,n,cm.get(first,'A'))
            elif tid.startswith('BR:') and (b,y) in bidx: internal(row[9],rawbr.title,bidx[b,y])
            elif (b,y) in panelidx: internal(row[9],data.title,panelidx[b,y]); row[9].value='Mở dòng panel'
            else: row[9].value='Chưa có dữ liệu'
            ext(row[10],row[11].value); ext(row[13],source(b,y,tid.startswith('BR:'))[2])
            if http(row[17].value): ext(row[17],row[17].value)
            if tid.startswith(('ROA:','LLP:')):
                for c in row[7:9]: c.number_format='0.0000%'
    ah=list(log[0])+['Mở dữ liệu','Mở nguồn','URL tra cứu','Loại nguồn']
    put(audit,ah)
    for r in log:
        b,y=r['Bank_ID'],int(r['Year']); u,typ,_=source(b,y,'chi nhánh' in r['Issue'].lower())
        put(audit,[val(r[c]) if c in ('Year','Original','Calculated','In_Sample_19') else r[c] for c in log[0]]+['Mở dữ liệu','Mở nguồn',u,typ])
    format_sheet(audit,{3:24,4:56,5:22,6:22,8:20,9:20,10:65,11:40},(4,10,11))
    for row in audit.iter_rows(min_row=2):
        b,y=row[0].value,row[1].value; src=row[2].value
        if src in raw_idx:
            sn,n,_=raw_idx[src]; internal(row[7],sn,n)
        elif (b,y) in panelidx: internal(row[7],data.title,panelidx[b,y]); row[7].value='Mở dòng panel'
        ext(row[8],row[9].value)
    print('[09/09] Xuất Excel, CSV mẫu 19 và hồ sơ tiến độ',flush=True)
    dash.append(['THEO DÕI XỬ LÝ DỮ LIỆU – 19 NGÂN HÀNG'])
    dash.merge_cells('A1:F1')
    dash.append(['Nhóm công việc','Tổng đầu việc','Chưa xử lý','Đang xử lý','Đã xác minh','Không áp dụng'])
    for s in TASK_SHEETS:
        n=dash.max_row+1; end=tasksheets[s].max_row
        dash.append([s,len(tasks[s])]+[f'=COUNTIF({s}!P2:P{max(end,2)},"{status}")' for status in STATUSES])
        internal(dash.cell(n,1),s,1)
    last=dash.max_row; dash.append(['Tổng']+[f'=SUM({get_column_letter(i)}3:{get_column_letter(i)}{last})' for i in range(2,7)])
    dash.append(['Tiến độ xác minh',f'=IFERROR(E{last+1}/(B{last+1}-F{last+1}),0)']); dash.cell(dash.max_row,2).number_format='0.0%'
    dash.append(['Số ghi nhận audit',len(log)])
    dash.append(['Phạm vi','19 ngân hàng, 2013–2024; ROA lịch sử 2011–2012 là đầu vào bổ sung.'])
    dash.append(['Nguồn','Liên kết nội bộ mở bản sao dòng gốc. Liên kết web là địa chỉ tra cứu, chưa xác minh từng chỉ tiêu.'])
    dash.append(['Tiến độ','Các ô nền xanh nhạt là trường nhập liệu. Giá trị xác minh không tự ghi đè BCTC.'])
    dash.append(['Bảo toàn','Lưu file theo dõi đã điền; đặt tại audit/review.xlsx trước lần chạy mới nếu muốn giữ tiến độ.'])
    dash.append(['Lưu ý','Các nhiệm vụ có thể liên quan cùng một ngân hàng–năm; tổng đầu việc không phải số lỗi.'])
    dash.sheet_view.showGridLines=False; dash.freeze_panes='B3'
    for row in dash:
        for c in row:
            c.font=Font(name='Times New Roman',size=12,bold=c.row in [1,2,last+1])
            c.alignment=Alignment(vertical='center',wrap_text=True)
            if c.row in [1,2]: c.fill=PatternFill('solid',fgColor='263D48'); c.font=Font(name='Times New Roman',size=12,bold=True,color='FFFFFF')
    dash.column_dimensions['A'].width=34
    for col in 'BCDEF': dash.column_dimensions[col].width=22
    for r in range(last+4,dash.max_row+1):
        dash.merge_cells(start_row=r,start_column=2,end_row=r,end_column=6); dash.row_dimensions[r].height=36
    dash.row_dimensions[1].height=36; dash.row_dimensions[2].height=30
    for r in range(3,3+len(TASK_SHEETS)): internal(dash.cell(r,1),TASK_SHEETS[r-3],1)
    path=out/'Theo_doi_xu_ly_19_ngan_hang.xlsx'; wb.save(path)
    # Kiểm tra file đã ghi được, các liên kết là hyperlink thật thay vì chuỗi HYPERLINK.
    check=load_workbook(path)
    assert check['01_Uu_tien']['J2'].hyperlink.location
    assert http(check['01_Uu_tien']['K2'].hyperlink.target)
    assert check['01_Uu_tien']['N2'].hyperlink.target.startswith('https://')
    assert check['06_Du_lieu'].max_row==len(p)+1
    assert check['08_Audit_19'].max_row==len(log)+1
    check.close()
    for fname,records,fields in [('audit_19.csv',log,list(log[0])),('branches_19.csv',br,list(br[0])),('tasks_19.csv',[r for s in TASK_SHEETS for r in tasks[s]],HEAD)]:
        with (out/fname).open('w',encoding='utf-8-sig',newline='') as f:
            w=csv.DictWriter(f,fieldnames=fields); w.writeheader(); w.writerows(records)
    print('Mẫu 19: '+str(len(p))+' dòng panel; '+str(len(log))+' ghi nhận; '+str(len(taskids))+' đầu việc.',flush=True)
    for s in TASK_SHEETS: print(s+': '+str(len(tasks[s])),flush=True)
    return tasks

if __name__=='__main__':
    a=argparse.ArgumentParser(); a.add_argument('--out',type=Path,required=True); a.add_argument('--finance',type=Path,required=True); a.add_argument('--branches',type=Path,required=True); a.add_argument('--review',type=Path,default=ROOT/'audit/review.xlsx')
    args=a.parse_args(); build(args.out,args.finance,args.branches,args.review)
