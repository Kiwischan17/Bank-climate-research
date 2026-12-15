"""Bốn đầu ra làm việc tối giản. Dữ liệu ứng viên, không ghi đè nguồn, không điền khống."""
import argparse,csv,math,re,os
from pathlib import Path
from collections import Counter,defaultdict
from openpyxl import Workbook,load_workbook
from openpyxl.styles import Font,Alignment
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

ERR={'#REF!','#DIV/0!','#VALUE!','#NAME?','#N/A','#NUM!','#NULL!','#SPILL!','#CALC!'}
PCT='0.0000%'; DEC='0.000000'; MONEY='#,##0.###'
NUM=re.compile(r'[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?')
MONEYFIELDS={'Assets','Provision','Loans','Liabilities','Deposits','Equity','Profit'}
RATIOFIELDS={'NPL','LDR','LLP','CG','ROA','CAP','CPI','GDPG','SD','ROA_calc','CAP_calc','LLP_candidate','LDR_calc','CG_calc','SD_ROA_3Y','ROA_t_2','ROA_t_1','ROA_t','Weight'}
def read(p):
    with p.open(encoding='utf-8-sig',newline='') as f:return list(csv.DictReader(f))
def num(v,percent=False):
    if v is None:return None
    s=str(v).strip()
    if percent and s.endswith('%'):
        a=num(s[:-1]);return a/100 if a is not None else None
    if not NUM.fullmatch(s):return None
    try:
        x=float(s)
        if math.isfinite(x):return int(x) if x.is_integer() else x
    except (ValueError,OverflowError):pass
    return None
def literal(v):
    if v is None or v=='':return None
    if isinstance(v,float) and not math.isfinite(v):return None
    if isinstance(v,str) and v in ERR:return 'Giá trị nguồn lỗi: '+v
    return v
def write_sheet(wb,name,head,rows,formats=None,widths=None,first=False):
    ws=wb.active if first else wb.create_sheet(name)
    ws.title=name
    formats=formats or {};widths=widths or {}
    ws.append(head)
    for row in rows:
        for i,value in enumerate(row,1):
            c=ws.cell(ws.max_row+1,i) if i==1 else ws.cell(rownum,i)
            if i==1:rownum=c.row
            value=literal(value)
            c.value=value
            if isinstance(value,str):c.data_type='s'
    for row in ws.iter_rows():
        for c in row:
            c.font=Font(name='Times New Roman',size=13,bold=c.row==1,color='000000')
            c.alignment=Alignment(vertical='center',wrap_text=c.row==1)
            if c.row>1 and isinstance(c.value,(int,float)) and head[c.column-1] in formats:
                c.number_format=formats[head[c.column-1]]
            if c.row>1 and isinstance(c.value,str) and head[c.column-1] in {'URL tra cứu','URL BCTC/BCTN đã xác minh','URL_source','Nguồn chi nhánh','Tìm theo năm'} and re.fullmatch(r'https?://\S+',c.value):
                c.hyperlink=c.value
    ws.freeze_panes='C2' if len(head)>2 else 'A2'
    ws.auto_filter.ref=ws.dimensions
    ws.row_dimensions[1].height=34
    for i,h in enumerate(head,1):
        ws.column_dimensions[get_column_letter(i)].width=widths.get(h,min(44,max(12,len(h)+3)))
    return ws
def dump(wb,name,rows,first=False):
    if not rows:return write_sheet(wb,name,['Thông tin'],[['Không có dòng']],first=first)
    head=list(dict.fromkeys(k for r in rows for k in r))
    # Lưu nội dung gốc ở dạng literal; chỉ chuyển cột số có nghĩa rõ ràng.
    numeric={'Year','Năm','Source_Row','Count','Weight','Total','Finance_present','Branch_present','Branch_complete','Region_rows','Records','Present','Missing','Missing_pct','Panel_rows','Banks','Finance','Branches','Matched','Matched_complete','lnZ_available','lnZ_and_branches','Lower','Upper'}
    formats={}
    def val(h,x):
        base=h.removesuffix('_original').removesuffix('_reference')
        if h in numeric or base in MONEYFIELDS|RATIOFIELDS|{'SIZE','Z','Z_score_3Y','lnZ_score','Balance_Gap'} or re.fullmatch(r'BR_R\d+_(Count|Weight|Total)',h):
            # Không đoán đơn vị, giữ chuỗi mơ hồ ở hồ sơ chi tiết.
            n=num(x,percent=base in RATIOFIELDS or h.endswith('_Weight'))
            if n is not None:return n
        return x
    for h in head:
        if h.removesuffix('_original').removesuffix('_reference') in RATIOFIELDS or h.endswith('_Weight'):formats[h]=PCT
    return write_sheet(wb,name,head,([val(h,r.get(h)) for h in head] for r in rows),formats,first=first)
def verified_save(wb,p,expected=None):
    wb.save(p); chk=load_workbook(p,read_only=True,data_only=False)
    if expected:
        for sheet,rows in expected.items():assert chk[sheet].max_row==rows+1,(sheet,chk[sheet].max_row,rows)
    for s in chk:
        for row in s.iter_rows():
            for c in row:
                assert c.data_type not in ('e','f'),(s.title,c.coordinate,c.value)
                assert c.value != '=',(s.title,c.coordinate,'Công thức trích xuất rỗng')
                assert not (isinstance(c.value,float) and not math.isfinite(c.value))
    chk.close()

def build(root,delivery,run_id,sha):
    delivery.mkdir(parents=True,exist_ok=True)
    s1=root/'01_Chuan_hoa';s2=root/'02_Ghep_du_lieu_goc';s3=root/'03_Khuyet_tat';s4=root/'04_Kiem_toan';s5=root/'05_Theo_doi'
    ids=read(s1/'bank_id.csv');raw=read(s2/'panel_raw_19.csv');panel=read(s4/'panel_19.csv');regions=read(s2/'region_dictionary.csv');branch=read(s2/'branch_long_19.csv')
    defects=read(s3/'data_defects_19.csv');out=read(s3/'outlier_candidates.csv');audit=read(s4/'audit_log_19.csv');tasks=read(s5/'tasks_19.csv');summary=read(s4/'summary_19.csv')[0];macro=read(s4/'macro.csv')
    key=lambda r:(r['Bank_ID'],int(r['Year']))
    pr={key(r):r for r in panel};rr={key(r):r for r in raw}
    assert len(pr)==len(rr)==len(panel)==len(raw)==228 and set(pr)==set(rr)
    assert len(ids)==19 and len(branch)==len({(*key(r),r['Region']) for r in branch})
    bg=defaultdict(list);ag=defaultdict(list)
    for r in branch:bg[key(r)].append(r)
    for r in audit:ag[key(r)].append(r['Issue'])
    # Phân loại theo dấu hiệu số học, không tự xác nhận nguồn.
    diff=[];other=[]
    for r in defects:
        if r['Category']!='Khác biệt giữa nguồn':other.append(r);continue
        f=r['Field'];a=num(r['Detail'].split(': ',1)[-1]);bv=num(r['Value'],percent=f in RATIOFIELDS)
        if f in ('Z','SD'):group='03 - Chỉ tiêu Z/SD cũ';action='Giữ lịch sử; không dùng làm biến hồi quy mới; kiểm tra định dạng.'
        elif a is None or bv is None:group='04 - Cần đối chiếu';action='Kiểm tra định dạng và BCTC.'
        elif f in MONEYFIELDS and abs(a-1000*bv)<=1.0000001:
            group='01 - Nghi khác đơn vị x1000';action='Chốt đơn vị BCTC và Sheet2; chỉ quy đổi sau khi xác nhận.'
        elif f in MONEYFIELDS and abs(a-bv)<=1.0000001:
            group='02 - Nghi làm tròn';action='Chốt độ chính xác nguồn; giữ Sheet2.'
        elif f in RATIOFIELDS and abs(a-bv)<=0.0000500001:
            group='02 - Nghi làm tròn';action='Khớp sau làm tròn 0,01 điểm %; giữ độ chính xác Sheet2.'
        else:group='04 - Cần đối chiếu';action='Đối chiếu BCTC; nếu ROA thì xử lý theo Task_ID ROA tương ứng.'
        diff.append({'Mã NH':r['Bank_ID'],'Năm':int(r['Year']),'Chỉ tiêu':f,'Sheet2':a,'Tổng hợp (gốc)':r['Value'],'Tổng hợp (số)':bv,'Nhóm':group,'Vị trí nguồn':r['Source'],'Việc cần làm':action})
    dc=Counter(r['Nhóm'] for r in diff)
    assert len(diff)==sum(dc.values())
    # 01: bảng dùng cho bước tiếp theo, chỉ số hoặc ô trống trong các cột định lượng.
    fields=[
      ('lnZ_score','lnZ',DEC),('ROA_calc','ROA',PCT),('CAP_calc','CAP',PCT),('LLP_candidate','LLP_ung_vien',PCT),
      ('NPL_original','NPL_goc',PCT),('SIZE','SIZE',DEC),('LDR_calc','LDR',PCT),('CG_calc','CG',PCT),
      ('GDPG','GDPG',PCT),('CPI','CPI',PCT),
      ('Assets','Tong_tai_san',MONEY),('Liabilities','No_phai_tra',MONEY),('Equity','Von_chu_so_huu',MONEY),
      ('Profit','LNST',MONEY),('Loans','Du_no',MONEY),('Deposits','Tien_gui_KH',MONEY),('Provision','Du_phong_goc',MONEY),
      ('SD_ROA_3Y','SD_ROA_3_nam',PCT),('Z_score_3Y','Z_3_nam',DEC)]
    bc=[('BR_'+r['Region_ID']+'_'+t,('SL | ' if t=='Count' else 'TL | ')+r['Region_original'],'0' if t=='Count' else PCT) for t in ('Count','Weight') for r in regions]
    head=['Bank_ID','Year']+[h for _,h,_ in fields]+['Tong_diem_giao_dich']+[h for _,h,_ in bc]+['Co_tai_chinh','Co_chi_nhanh','Du_8_vung_so_hoc','Du_bien_tai_chinh_ung_vien','So_ghi_nhan_kiem_toan','Ly_do_chua_san_sang','Vi_tri_nguon_tai_chinh']
    fmt={h:f for _,h,f in fields+bc};fmt['Tong_diem_giao_dich']='0'
    rows=[];ready=0;missing_model=Counter()
    model=['lnZ_score','ROA_calc','CAP_calc','LLP_candidate','NPL_original','SIZE','LDR_calc','CG_calc','GDPG','CPI']
    for k,p in sorted(pr.items()):
        r=rr[k];g=bg[k];totals=[num(x['Total']) for x in g];total=totals[0] if totals and totals[0] is not None and all(t==totals[0] for t in totals) else None
        values=[num(p.get(f),percent=f in RATIOFIELDS or f=='NPL_original') for f,_,_ in fields]
        # NPL của 2024 không đưa vào bảng ứng viên vì chưa xác minh BCTC.
        if k[1]==2024:values[4]=None
        missing=[f for f in model if num(p.get(f),percent=True) is None or (f=='NPL_original' and k[1]==2024)]
        missing_model.update(missing)
        complete=not missing and p['Branch_complete']=='1';ready+=int(complete)
        reason=[]
        if missing:reason.append('Thiếu/chưa xác minh: '+', '.join(missing))
        if p['Branch_complete']!='1':reason.append('Thiếu mạng lưới hợp lệ')
        if ag[k]:reason.append(str(len(ag[k]))+' ghi nhận kiểm toán')
        reason.append('Chưa xác minh địa lý, LLP/NPL và dữ liệu khí hậu')
        rows.append([k[0],k[1],*values,total,*[num(r.get(f),percent=f.endswith('_Weight')) for f,_,_ in bc],int(p['Finance_present']),int(p['Branch_present']),int(p['Branch_complete']),int(complete),len(ag[k]),'; '.join(reason),p['Source']])
    assert ready==int(summary['lnZ_and_branches'])
    wb=Workbook()
    write_sheet(wb,'Panel_19',head,rows,fmt,{'Ly_do_chua_san_sang':60,'Vi_tri_nguon_tai_chinh':25},first=True)
    # Không lặp tài chính ở bảng vùng; dùng khóa để ghép khi có cú sốc khí hậu.
    bh=['Bank_ID','Year','Region','So_diem_giao_dich','Ty_trong','Tong_diem_giao_dich','Vi_tri_Excel','Nguon chi nhánh','Trang_muc']
    write_sheet(wb,'Theo_vung',bh,([r['Bank_ID'],int(r['Year']),r['Region'],num(r['Count']),num(r['Weight'],True),num(r['Total']),r['Source'],r['URL_source'],r.get('Cot_I_Trang/mục phụ lục và thuyết minh')] for r in sorted(branch,key=lambda r:(*key(r),r['Region']))),{'Ty_trong':PCT},{'Region':38,'Nguon chi nhánh':50})
    verified_save(wb,delivery/'01_Ghep_du_lieu.xlsx',{'Panel_19':228,'Theo_vung':len(branch)})
    # 02: chỉ file này để xử lý; giữ Task_ID và trường review tương thích.
    wb=Workbook()
    metrics=[('Ngân hàng',len(ids)),('Khóa ngân hàng–năm',len(panel)),('Có tài chính',int(summary['Finance'])),('Có chi nhánh',int(summary['Branches'])),('Có đủ 8 vùng và tài chính',int(summary['Matched_complete'])),('Đủ biến tài chính ứng viên và mạng lưới',ready),('Đủ điều kiện chạy mô hình khí hậu đã xác minh',0),('Ghi nhận kiểm toán',len(audit)),('Đầu việc nguồn hiện có',len(tasks)),('Khuyết tật khác ngoài so sánh nguồn',len(other)),('Ứng viên ngoại lệ IQR',len(out)),*sorted(dc.items())]
    write_sheet(wb,'Tong_hop',['Nội dung','Số lượng'],metrics,first=True)
    th=[h for h in tasks[0] if h not in ('Mở dữ liệu gốc','Mở nguồn tra cứu','Tìm theo năm')]
    th.insert(th.index('Người xử lý'),'Tìm theo năm')
    from urllib.parse import quote_plus
    def taskrow(t):
        t=dict(t);t['Tìm theo năm']='https://www.google.com/search?q='+quote_plus(t['Mã NH']+' báo cáo tài chính hợp nhất '+t['Năm'])
        t['Năm']=num(t['Năm']);return [t.get(h) for h in th]
    ws=write_sheet(wb,'Can_xac_minh',th,(taskrow(t) for t in sorted(tasks,key=lambda t:(t['Ưu tiên'],t['Task_ID']))),widths={'Nội dung':48,'URL tra cứu':45,'URL BCTC/BCTN đã xác minh':45,'Tìm theo năm':38})
    col=get_column_letter(th.index('Trạng thái')+1)
    # Dùng đúng trạng thái đang được build_tracker chấp nhận.
    statuses=sorted({t['Trạng thái'] for t in tasks if t['Trạng thái']})
    # Không giới hạn lựa chọn theo snapshot chỉ có Chưa xử lý.
    ws.column_dimensions[col].width=22
    dump(wb,'Nhat_ky_kiem_toan',audit)
    dump(wb,'Khuyet_tat',other)
    dh=list(diff[0]);write_sheet(wb,'Doi_chieu_nguon',dh,([r[h] for h in dh] for r in sorted(diff,key=lambda r:(r['Nhóm']!='04 - Cần đối chiếu',r['Nhóm'],r['Mã NH'],r['Năm'],r['Chỉ tiêu']))),widths={'Việc cần làm':60,'Vị trí nguồn':32,'Nhóm':32})
    dump(wb,'Ngoai_le_IQR',out)
    decisions=[
     ('D01','Phạm vi','19 NH, 2013–2024; loại SHBVN, giữ SHB; năm 2024 còn thiếu','Đã chốt phạm vi, chưa chốt xử lý thiếu'),
     ('D02','BCTC','BCTC hợp nhất kiểm toán nếu có; ngân hàng không có báo cáo hợp nhất dùng báo cáo đơn lẻ phù hợp và ghi rõ; đơn vị thống nhất','Chưa xác minh'),
     ('D03','lnZ/ROA/CAP','ROA = LNST/tài sản cuối kỳ; CAP = vốn/tài sản; SD mẫu ROA t−2,t−1,t; log một lần; cần ROA 2011–2012 hoặc bắt đầu 2015','Chờ xác nhận phương pháp'),
     ('D04','LLP/NPL','LLP = chi phí dự phòng rủi ro tín dụng trong kỳ/dư nợ gộp; NPL = nợ nhóm 3–5/dư nợ gộp; không dùng số dư dự phòng thay chi phí','Chưa xác minh'),
     ('D05','Địa lý','Chốt danh sách tỉnh của từng vùng, TP.HCM tách khỏi Đông Nam Bộ; không gộp Đông Bắc Bộ với Trung du và miền núi phía Bắc nếu không cùng phạm vi','Chưa xác minh'),
     ('D06','Khí hậu','Bổ sung dữ liệu mưa/hạn và công thức cú sốc theo vùng–năm; ghép bằng cùng địa giới; trọng số chi nhánh năm t, kiểm tra t−1','Chưa có dữ liệu trong bộ hiện tại'),
     ('D07','Mô hình','FE ngân hàng và năm; GDPG/CPI quốc gia bị hấp thụ bởi FE năm; không tự winsorize, không điền 0; cụm theo NH và wild bootstrap khi thích hợp','Chờ chốt đặc tả'),
     ('D08','Chênh nguồn','Chấp nhận phân nhóm số học để ưu tiên, không mặc nhiên xác nhận đơn vị; đối chiếu 8 ROA SSB trong nhóm ROA có sẵn','Chờ xác nhận')]
    write_sheet(wb,'Can_chot',['Mã','Vấn đề','Phương án đề xuất','Trạng thái','Xác nhận / điều chỉnh'],([*d,None] for d in decisions),widths={'Phương án đề xuất':85,'Xác nhận / điều chỉnh':45})
    verified_save(wb,delivery/'02_Kiem_tra.xlsx',{'Can_xac_minh':len(tasks),'Nhat_ky_kiem_toan':len(audit),'Doi_chieu_nguon':len(diff),'Ngoai_le_IQR':len(out)})
    # 03: hồ sơ từng bước, giá trị gốc và nguồn truy xuất, không cần mở thường xuyên.
    wb=Workbook()
    write_sheet(wb,'00_Cac_buoc',['Bước','Sản phẩm','Trạng thái'],[
      ('01','Mã ngân hàng, bảng tài chính nguồn, công thức gốc, vùng và chi nhánh','Đã chuẩn hóa khóa, không thay giá trị'),
      ('02','Bảng ghép thô 228 dòng; lựa chọn nguồn và độ phủ khóa','Đã ghép'),
      ('03','Thiếu dữ liệu, nhật ký khuyết tật và chênh nguồn trong 02_Kiem_tra.xlsx','Đã phát hiện, chưa xác minh'),
      ('04','Panel kiểm toán đầy đủ; biến vĩ mô tham chiếu','Đã tính ứng viên'),
      ('05','Đầu việc trong 02_Kiem_tra.xlsx','Chưa xử lý hết'),
      ('06','Tiền xử lý và hồi quy','Chưa thực hiện')],first=True)
    for name,path in [
      ('01_Ma_NH',s1/'bank_id.csv'),('01_Sheet2',s1/'finance_sheet2.csv'),('01_Tong_hop',s1/'finance_tong_hop.csv'),('01_Sheet1',s1/'finance_sheet1.csv'),
      ('01_Cong_thuc_goc',s1/'source_formulas.csv'),('01_Tu_dien_cot',s1/'column_dictionary.csv'),('01_Khoa_loai',s1/'excluded_or_invalid_keys.csv'),
      ('01_Chi_nhanh',s1/'branches_standardized.csv'),('01_Danh_muc_vung',s2/'region_dictionary.csv'),
      ('02_Ghep_tho',s2/'panel_raw_19.csv'),('02_Chon_nguon',s2/'source_selection.csv'),('02_Do_phu',s2/'key_coverage.csv'),
      ('03_Thieu_theo_bien',s3/'missing_by_field.csv'),('03_Thong_ke',s3/'defect_summary.csv'),
      ('04_Panel_day_du',s4/'panel_19.csv'),('04_Macro',s4/'macro.csv'),('04_Thong_ke',s4/'audit_summary_19.csv')]:
        records=read(path)
        if name=='04_Panel_day_du':
            records=[{k:v for k,v in r.items() if not k.endswith('_formula_original')} for r in records]
        dump(wb,name,records)
    formula_rows=read(s1/'source_formulas.csv')
    assert formula_rows and all(r['Formula'].strip() not in ('','=') for r in formula_rows)
    panel_check=wb['04_Panel_day_du']
    assert not any(str(c.value).endswith('_formula_original') for c in panel_check[1])
    print(f'Công thức nguồn: {len(formula_rows)} dòng; không có dấu = đơn lẻ; chỉ lưu trong hồ sơ công thức.',flush=True)
    definition=[['Bank_ID','Mã ngân hàng','Khóa cấp ngân hàng–năm'],['Year','Năm','2013–2024'],*[[h,f,'Ứng viên, xem công thức và điều kiện trong NOTE; số tiền chưa xác minh đầy đủ đơn vị'] for f,h,_ in fields],*[[h,f,'Tên vùng gốc; ô trống không đồng nghĩa bằng 0'] for f,h,_ in bc]]
    write_sheet(wb,'Tu_dien_bang_ghep',['Cột','Tên kỹ thuật','Ghi chú'],definition)
    verified_save(wb,delivery/'03_Chi_tiet_tung_buoc.xlsx',{'02_Ghep_tho':228,'04_Panel_day_du':228,'01_Chi_nhanh':len(branch)})
    # 04: note dùng để chốt, có con số và hành động cụ thể, không hứa đã xác minh.
    counter=Counter(t['Task_ID'].split(':')[0] for t in tasks)
    roa=[r for r in audit if r['Issue'].startswith('ROA lệch')];bal=[r for r in audit if r['Issue'].startswith('Lệch phương trình')]
    banks_by_region=defaultdict(set)
    for r in branch:banks_by_region[r['Region']].add(r['Bank_ID'])
    missing24=[p['Bank_ID'] for p in panel if p['Year']=='2024' and p['Finance_present']=='0']
    note=f"""# NOTE – Chốt dữ liệu trước khi chạy mô hình
Phiên bản GitHub run {run_id}, commit {sha}.
Phạm vi: 19 ngân hàng, 2013–2024. Các file là kết quả kiểm toán, chưa phải dữ liệu hồi quy đã xác minh.

## 1. Đọc đúng bốn file
- 01_Ghep_du_lieu.xlsx: Panel_19, 228 khóa ngân hàng–năm, chỉ tiêu tài chính ứng viên và số lượng/tỷ trọng theo tên vùng gốc; Theo_vung, {len(branch)} dòng vùng. Không hồi quy trên bảng vùng.
- 02_Kiem_tra.xlsx: Can_xac_minh có {len(tasks)} đầu việc; điền Người xử lý, Trạng thái, Giá trị đã xác minh, URL BCTC/BCTN, Trang PDF, Đơn vị, Phạm vi báo cáo, Ghi chú. Can_chot ghi các quyết định phương pháp. Các trang khác là bằng chứng, không phải tất cả đều là lỗi.
- 03_Chi_tiet_tung_buoc.xlsx: hồ sơ nguồn, công thức gốc đã khôi phục tham chiếu dùng chung dưới dạng văn bản tại 01_Cong_thuc_goc (không trộn vào 04_Panel_day_du), ghép thô, độ phủ, kiểm toán, vĩ mô và từ điển.
- 04_NOTE.md: tài liệu quyết định này. Không sửa trực tiếp các cột ứng viên trong file ghép; nhập giá trị có chứng cứ vào file kiểm tra trước. Nếu đưa file kiểm tra đã điền vào audit/review.xlsx, Task_ID và trường tiến độ của chương trình cũ được giữ; việc áp dụng số liệu đã xác minh cần bước cập nhật nguồn có kiểm soát.

## 2. Tình trạng hiện tại
| Chỉ tiêu | Số lượng |
|---|---:|
| Ngân hàng | {len(ids)} |
| Khóa mục tiêu | {len(panel)} |
| Dòng tài chính | {summary['Finance']} |
| Dòng ngân hàng–năm có chi nhánh | {summary['Branches']} |
| Khớp tài chính và đủ 8 vùng về số học | {summary['Matched_complete']} |
| lnZ ứng viên | {summary['lnZ_available']} |
| Đủ các biến tài chính ứng viên và kiểm tra mạng lưới | {ready} |
| Ghi nhận kiểm toán | {len(audit)} |
| Đầu việc nguồn | {len(tasks)} |
| Quan sát đã xác minh đầy đủ để hồi quy khí hậu | 0 |

Có {ready} dòng ứng viên tài chính và mạng lưới trong 2015–2023, KHÔNG đồng nghĩa {ready} dòng đủ điều kiện chạy mô hình khí hậu. Chưa có bộ mưa/hạn vùng–năm trong đầu ra; chưa xác minh LLP/NPL, BCTC và địa giới. Ô trống trong cột số là thiếu/chưa xác minh, không phải lỗi Excel và không phải 0. Số 0 ghi trong nguồn được giữ. Không có công thức Excel hoạt động trong các file đầu ra; các giá trị được tính bằng pipeline và xuất snapshot. Định dạng mơ hồ giữ nguyên ở hồ sơ chi tiết, không đưa vào cột số ứng viên.

## 3. Việc cần xử lý ngay – theo thứ tự
### A. Chốt phạm vi và nguồn tài chính
Giữ 19 NH; BVB, PGB, BAOVIETBANK, SHBVN ngoài mẫu. Thiếu 17 dòng tài chính 2024: {', '.join(missing24)}. BID 2024 (Tổng hợp!25) chỉ có chuỗi tài sản 2,760,693 chưa xác nhận định dạng; VPB 2024 (Tổng hợp!13) có số liệu nhưng chưa xác nhận đơn vị. Cả hai chưa được đưa vào các chỉ tiêu tài chính ứng viên. Có {counter['FIN24']} đầu việc FIN24.
Cần: thu BCTC 2024 đầy đủ, ưu tiên BCTC hợp nhất đã kiểm toán, ghi đơn vị và phạm vi từng báo cáo, đối chiếu số tiền rồi bổ sung. Không tự nhân 1.000 hoặc lấy năm trước. Nếu không thể bổ sung, chốt mẫu không cân bằng hoặc đổi giai đoạn và báo cáo lý do; không tự coi 2024 đủ dữ liệu.

### B. Sai lệch kế toán ({len(bal)} trường hợp) – ưu tiên cao
Đối chiếu tổng tài sản = nợ phải trả + vốn chủ sở hữu; ngưỡng cảnh báo đang dùng là max(2 đơn vị nguồn, 0,1% tài sản). Không ép cân bằng bằng cách tự sửa một chỉ tiêu.
| NH | Năm | Vị trí | Tài sản − Nợ − Vốn chủ (đơn vị nguồn) |
|---|---:|---|---:|
"""+'\n'.join(f"| {r['Bank_ID']} | {r['Year']} | {r['Source']} | {r['Original']} |" for r in bal)+f"""

### C. ROA và lnZ – ưu tiên cao
ROA tính lại = LNST / tài sản cuối kỳ (đề xuất cần chốt; ROA công bố có thể dùng tài sản bình quân hoặc phạm vi khác). Có {len(roa)} trường hợp lệch trên 0,5 điểm phần trăm; kiểm tra LNST, tài sản và phương pháp, không mặc định ROA gốc sai.
| NH | Năm | Vị trí | ROA gốc (%) | ROA tính lại (%) |
|---|---:|---|---:|---:|
"""+'\n'.join(f"| {r['Bank_ID']} | {r['Year']} | {r['Source']} | {100*float(r['Original']):.4f} | {100*float(r['Calculated']):.4f} |" for r in roa)+f"""

lnZ = ln[(ROA_t + CAP_t)/SD_mẫu(ROA_t−2,ROA_t−1,ROA_t)], CAP = vốn chủ/tài sản. Không lấy Z hoặc SD cũ, không log hai lần; SD phải dương và Z phải dương. Có 40 dòng tài chính hiện hữu chưa tính được lnZ: 38 dòng 2013–2014 thiếu lịch sử và 2 dòng 2024 bị chặn. 17 dòng tài chính 2024 chưa tồn tại là vấn đề riêng. {counter['HIST']} đầu việc ROA lịch sử 2011–2012. Nếu muốn tính lnZ cho 2013–2014, thu ROA theo cùng định nghĩa; nếu chấp nhận bắt đầu 2015, ghi rõ mất cửa sổ khởi tạo. CG cần dư nợ năm trước, hiện 2013 chưa có CG tính lại. Muốn giữ 2013 cần thu thêm dư nợ 2012.
Sau khi sửa ROA/CAP, tính lại lnZ cho các năm bị ảnh hưởng trong cửa sổ trượt.

### D. LLP/NPL – không được bỏ qua trước mô hình
{counter['LLP']} dòng có LLP ứng viên cần xác minh. Tử số LLP phải là CHI PHÍ dự phòng rủi ro tín dụng trong kỳ, không phải số dư dự phòng cuối kỳ; mẫu số dư nợ gộp cuối kỳ. Dòng gốc có thể lấy dự phòng/tổng tài sản nên không dùng nguyên tỷ lệ cũ. NPL = nợ nhóm 3–5/dư nợ gộp; NPL hiện là tỷ lệ gốc chưa xác minh. Kiểm tra khoản mục, đơn vị, phạm vi hợp nhất, trang BCTC và cùng quy ước thời gian. NPL cần xác minh theo từng NH–năm; đây là đầu việc bổ sung phương pháp trong Can_chot, chưa nằm trong {len(tasks)} Task_ID cũ. Không đưa LLP chưa xác minh vào phân tích trung gian.

### E. Mạng lưới và địa giới
Thiếu VPB 2013 và TCB 2013 (2 khóa, 16 dòng vùng). Các {len(branch)} dòng hiện có đều có số đếm, tỷ trọng và thông tin nguồn ghi sẵn trong file. Link ghi sẵn chưa đồng nghĩa đã kiểm tra BCTN. Có {len(regions)} tên vùng gốc, trong khi từng ngân hàng–năm có đủ 8 dòng về số học. Hai tên phía Bắc:
- Đông Bắc Bộ: {', '.join(sorted(banks_by_region['Đông Bắc Bộ']))}.
- Trung du và miền núi phía Bắc: {', '.join(sorted(banks_by_region['Trung du và miền núi phía Bắc']))}.
Chốt bảng tỉnh thuộc vùng, TP.HCM không tính lặp trong Đông Nam Bộ, nhất quán địa giới qua các năm; xác minh điểm giao dịch thực sự thuộc phạm vi nghiên cứu. Không gộp hai tên miền Bắc hoặc điền 0 nếu chưa có bằng chứng. Tỷ trọng = số điểm vùng / tổng điểm ngân hàng–năm; tổng 1. Thiếu năm 2013 của hai ngân hàng cần bổ sung nếu dùng giai đoạn đó. Nếu dùng trọng số trễ, phải có chi nhánh năm trước tương ứng.

### F. 2.713 khác biệt giữa hai trang nguồn: ưu tiên theo bản chất
| Nhóm | Số ghi nhận | Việc cần làm |
|---|---:|---|
| Nghi khác thang đo ×1.000 (sai lệch sau quy đổi ≤ 1 đơn vị nguồn) | {dc['01 - Nghi khác đơn vị x1000']} | Xác minh đơn vị; giữ nguyên số gốc đến khi chốt |
| Nghi làm tròn (tỷ lệ lệch ≤ 0,005 điểm %) | {dc['02 - Nghi làm tròn']} | Giữ độ chính xác nguồn chính; chốt quy tắc |
| Z và SD cũ | {dc['03 - Chỉ tiêu Z/SD cũ']} | Lưu lịch sử, không dùng cho lnZ mới; một số ô có thể bị Excel diễn giải thành ngày/số seri |
| Cần đối chiếu | {dc['04 - Cần đối chiếu']} | ROA SSB 2013–2020; đã nằm trong 11 ghi nhận ROA ở mục C |
| Tổng | {len(diff)} | Không phải số lỗi độc lập |
Phân loại trên chỉ dùng dấu hiệu số học, chưa chứng minh hai nguồn có đơn vị giống nhau hay khác nhau. Không tự sửa nguồn. Ví dụ VPB 2013: tài sản 121264 và 121.264; LDR 0.625852774... và 62.59%. Cả 8 chênh ROA SSB đã có Task_ID, không lập thêm việc trùng.
Ngoài chênh nguồn có {len(other)} ghi nhận cấu trúc/định dạng/thiếu dữ liệu: 20 thiếu dòng, 18 ô thiếu, 2 dòng trùng khóa của cùng khóa IVB 2023 trong Sheet1, 2 chưa xác minh đơn vị, 1 định dạng chưa xác định. IVB 2023 nguồn chọn là Sheet2; không xóa dòng nguồn khi chưa đối chiếu.

### G. Ngoại lệ, vĩ mô và mô hình
{len(out)} ứng viên IQR (1,5 × IQR theo năm, ít nhất 8 giá trị): không tự loại hay winsorize; quy mô ngân hàng lớn có thể là giá trị thật; kiểm tra số tiền, đơn vị, dấu, tỷ lệ trước khi quyết định. Dữ liệu vĩ mô tham chiếu có GDPG và CPI 2013–2024; lưu bản gốc và bản đối chiếu riêng. CPI 2016 nguồn gốc 4,70% so với tham chiếu khoảng 2,668%; GDPG cũng lệch một số năm. Chốt nguồn/cách đo thống nhất, lưu ngày tải. Tham chiếu lưu trong repository: GDP growth https://data.worldbank.org/indicator/NY.GDP.MKTP.KD.ZG?locations=VN ; CPI https://fred.stlouisfed.org/data/FPCPITOTLZGVNM . Chưa tái xác minh snapshot trong lần xuất này.
FE ngân hàng + năm: GDPG/CPI chung cho mọi ngân hàng trong cùng năm sẽ bị hấp thụ bởi FE năm; không ước lượng đồng thời hệ số riêng cho chúng với đầy đủ FE năm. Mô hình đề xuất dùng biến khí hậu theo NH–năm, SIZE, LDR, CG; LLP là biến trung gian khi đã xác minh. Cụm sai số theo NH, cân nhắc wild cluster bootstrap do chỉ 19 cụm; phương pháp bổ sung cần đặc tả riêng.

## 4. Điều kiện chuyển sang chạy mô hình
(1) Chốt giai đoạn và nguồn, xác minh số liệu có ảnh hưởng đến biến mô hình. (2) Chốt công thức ROA/CAP/LLP/NPL/CG/lnZ và đơn vị. (3) Có bảng tỉnh–vùng và dữ liệu mưa/hạn vùng–năm với định nghĩa cú sốc, kỳ chuẩn, nguồn, đơn vị; kiểm tra trọng số và độ phủ, không tự ghép 9 tên như 9 vùng độc lập. (4) Tính riêng từng biến tiếp xúc khí hậu = tổng theo vùng của tỷ trọng × cú sốc; kiểm tra độ nhạy trọng số trễ. (5) Ghép về một dòng NH–năm, ghi nhận thiếu, mẫu thực tế và kiểm tra khóa duy nhất, giá trị hữu hạn, miền tỷ lệ và biến không có biến thiên. (6) Chỉ chạy hồi quy sau khi đạt các kiểm tra; có thể chạy thử kỹ thuật trên dữ liệu ứng viên nếu gắn nhãn rõ, không coi là kết quả nghiên cứu.

## 5. Một câu xác nhận để chốt hướng xử lý
“Tôi xác nhận phương án giữ 19 ngân hàng, ưu tiên bổ sung 2024 và dữ liệu lịch sử 2011–2012, dùng BCTC kiểm toán cùng phạm vi và đơn vị đã xác minh, tính ROA trên tài sản cuối kỳ và lnZ trượt ba năm, LLP là chi phí dự phòng trong kỳ/dư nợ gộp và NPL là nợ nhóm 3–5/dư nợ gộp, giữ ô thiếu thay vì điền 0, không tự gộp vùng hoặc winsorize, xác minh địa giới và ghép dữ liệu mưa/hạn trước khi chạy FE ngân hàng–năm (GDPG/CPI không ước lượng riêng cùng FE năm); nếu có mục không đồng ý hoặc không đủ nguồn, ghi cụ thể trong Can_chot.”
Câu xác nhận là đồng ý quy trình, KHÔNG phải xác nhận các số liệu hay thay thế chứng cứ BCTC. Các mục cần chốt có thể nhập ở trang Can_chot của file 02.

## 6. Kiểm tra kỹ thuật xuất file
Ba workbook dùng bảng trơn, một hàng tiêu đề, font Times New Roman 13, không tô màu/không gộp ô. Kiểm tra lại số dòng, khóa và tất cả kiểu ô: không chứa ô công thức hoạt động hoặc ô lỗi Excel; giá trị không đủ căn cứ để trống trong bảng ghép và có lý do. Không thay đổi workbook nguồn, không áp dụng tự động kết quả review, chưa tiền xử lý/hồi quy.
"""
    (delivery/'04_NOTE.md').write_text(note,encoding='utf-8')
    assert {p.name for p in delivery.iterdir()}=={'01_Ghep_du_lieu.xlsx','02_Kiem_tra.xlsx','03_Chi_tiet_tung_buoc.xlsx','04_NOTE.md'}
    print(f'4 file bảng trơn: 228 khóa panel, {len(branch)} dòng vùng, {ready} ứng viên đủ tài chính/mạng lưới, {len(tasks)} đầu việc, {len(diff)} khác biệt phân loại: {dict(dc)}. Không có ô Excel kiểu lỗi/công thức.',flush=True)
if __name__=='__main__':
    ap=argparse.ArgumentParser();ap.add_argument('--root',type=Path,default=Path('outputs'));ap.add_argument('--delivery',type=Path,default=Path('delivery'));ap.add_argument('--run-id',default='local');ap.add_argument('--sha',default='local');a=ap.parse_args();build(a.root,a.delivery,a.run_id,a.sha)
