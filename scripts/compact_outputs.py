"""Bản trình bày gọn cho nhóm nghiên cứu; không thay đổi giá trị hay công thức kiểm toán."""
import argparse, csv, math, re, shutil, zipfile
from pathlib import Path
from collections import Counter, defaultdict
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.hyperlink import Hyperlink

NAVY='263D48'; LIGHT='EDF3F0'; WHITE='FFFFFF'; INK='222222'
PCT='0.0000%'; NUMBER='#,##0.####'; MONEY='#,##0.###'; INT='0'
def read(p):
    with p.open(encoding='utf-8-sig',newline='') as f: return list(csv.DictReader(f))
def v(x):
    if x is None or x=='': return None
    # Không diễn giải chuỗi dấu phân cách hoặc phần trăm chưa chuẩn hóa.
    try:
        n=float(x)
        return n if math.isfinite(n) else x
    except (ValueError,TypeError): return x
def safe(x):
    return "'"+x if isinstance(x,str) and x.startswith(('=','+','-','@')) else x
def add(w,row): w.append([safe(x) for x in row])
def celllink(c,url):
    m=re.search(r'https?://[^\s;,<>]+',str(url or ''))
    if m:
        c.hyperlink=m.group()
        c.font=Font(name='Times New Roman',size=12,color='174A7E',underline='single')
def nav(c,sheet):
    c.hyperlink=Hyperlink(ref=c.coordinate,location="'"+sheet+"'!A1",display=str(c.value))
    c.font=Font(name='Times New Roman',size=13,color='174A7E',underline='single',bold=True)
def spec(field,label,fmt=None,width=17,meaning='',group=''):
    return dict(field=field,label=label,fmt=fmt,width=width,meaning=meaning,group=group)
def table(wb,name,title,cols,records,dictionary,freeze='C4'):
    ws=wb.create_sheet(name); n=len(cols)
    ws.append([title]); ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=min(n,8))
    groups=[]
    for i,c in enumerate(cols,1):
        if not groups or groups[-1][0]!=c['group']: groups.append([c['group'],i,i])
        else: groups[-1][2]=i
    for label,a,b in groups:
        ws.cell(2,a,label or 'Thông tin')
        if a<b: ws.merge_cells(start_row=2,start_column=a,end_row=2,end_column=b)
    add(ws,[c['label'] for c in cols])
    for record in records:
        add(ws,[record.get(c['field']) for c in cols])
    ws.freeze_panes=freeze; ws.auto_filter.ref=f'A3:{get_column_letter(n)}{ws.max_row}'
    ws.sheet_view.showGridLines=False
    ws.row_dimensions[1].height=30; ws.row_dimensions[2].height=24; ws.row_dimensions[3].height=42
    for row in ws.iter_rows():
        for c in row:
            if c.row<=3:
                c.fill=PatternFill('solid',fgColor=NAVY if c.row in (1,3) else 'DCE7E3')
                c.font=Font(name='Times New Roman',size=13 if c.row==1 else 12,bold=True,color=WHITE if c.row in (1,3) else INK)
                c.alignment=Alignment(vertical='center',wrap_text=True)
            else:
                col=cols[c.column-1]; c.font=Font(name='Times New Roman',size=12,color=INK)
                if c.row%2==0: c.fill=PatternFill('solid',fgColor='F5F7F6')
                c.alignment=Alignment(vertical='center',wrap_text=col['width']>=32)
                if col['fmt'] and isinstance(c.value,(int,float)): c.number_format=col['fmt']
                if col['field']=='URL_source': celllink(c,c.value)
    for i,c in enumerate(cols,1):
        ws.column_dimensions[get_column_letter(i)].width=c['width']
        dictionary.append(dict(Sheet=name,Header=c['label'],Field=c['field'],Meaning=c['meaning'] or c['label'],Format=c['fmt'] or 'Văn bản / giá trị nguồn'))
    return ws
KEY=[spec('Bank_ID','Mã ngân hàng',width=15,meaning='Mã định danh đã chuẩn hóa',group='Định danh'),spec('Year','Năm',INT,10,'Năm nghiên cứu','Định danh')]
FIN=[
 ('NPL','NPL – Tỷ lệ nợ xấu',PCT,'Giá trị gốc, chưa xác minh nợ nhóm 3–5'),
 ('LDR','LDR – Cho vay / tiền gửi',PCT,'Tỷ lệ gốc'),
 ('Z','Z-score cũ',NUMBER,'Chỉ tiêu gốc; không dùng thay lnZ trượt ba năm'),
 ('LLP','LLP gốc',PCT,'Tỷ lệ dự phòng gốc; chưa xác minh'),
 ('CG','CG – Tăng trưởng tín dụng',PCT,'Giá trị gốc'),
 ('ROA','ROA – Sinh lời tài sản',PCT,'Giá trị gốc'),
 ('CAP','CAP – Vốn / tài sản',PCT,'Giá trị gốc'),
 ('Assets','Tổng tài sản',MONEY,'Số tiền nguồn; đơn vị cần xác minh'),
 ('Provision','Khoản dự phòng',MONEY,'Chưa xác định chi phí trong kỳ hay số dư'),
 ('Loans','Dư nợ cho vay',MONEY,'Số tiền nguồn'),
 ('Liabilities','Nợ phải trả',MONEY,'Số tiền nguồn'),
 ('Deposits','Tiền gửi khách hàng',MONEY,'Số tiền nguồn'),
 ('Equity','Vốn chủ sở hữu',MONEY,'Số tiền nguồn'),
 ('Profit','Lợi nhuận sau thuế',MONEY,'Số tiền nguồn'),
 ('CPI','CPI gốc',PCT,'Lạm phát gốc'),
 ('GDPG','GDPG gốc',PCT,'Tăng trưởng GDP gốc'),
 ('SD','Độ lệch chuẩn ROA cũ',PCT,'Độ lệch chuẩn gốc; không dùng cho cửa sổ mới')]
CALC=[
 ('lnZ_score','lnZ-score',NUMBER,'Logarit tự nhiên Z-score dương; ứng viên'),
 ('ROA_calc','ROA tính lại',PCT,'LNST / tài sản cuối kỳ; ứng viên'),
 ('CAP_calc','CAP tính lại',PCT,'Vốn chủ sở hữu / tổng tài sản'),
 ('LLP_candidate','LLP ứng viên',PCT,'Dự phòng / dư nợ; cần xác minh tử số là chi phí trong kỳ'),
 ('NPL_original','NPL gốc',PCT,'Chưa xác minh nợ nhóm 3–5'),
 ('SIZE','SIZE – Quy mô',NUMBER,'Logarit tự nhiên tổng tài sản theo đơn vị nguồn chấp nhận'),
 ('LDR_calc','LDR tính lại',PCT,'Dư nợ / tiền gửi khách hàng'),
 ('CG_calc','CG tính lại',PCT,'Tăng trưởng dư nợ so với năm trước'),
 ('GDPG','GDPG tham chiếu',PCT,'Chuỗi WDI lưu tại nguồn tham chiếu'),
 ('CPI','CPI tham chiếu',PCT,'Chuỗi WDI qua FRED lưu tại nguồn tham chiếu')]
def calc_specs(group='Chỉ tiêu ứng viên'):
    return [spec(k,l,f,19,m,group) for k,l,f,m in CALC]
def branch_specs(regions):
    return [spec('BR_'+r['Region_ID']+'_'+typ,r['Region_original'],INT if typ=='Count' else PCT,24,
                 ('Số điểm giao dịch gốc' if typ=='Count' else 'Tỷ trọng gốc')+' – '+r['Region_original']+'; ô trống không phải 0',
                 'Số điểm giao dịch theo vùng' if typ=='Count' else 'Tỷ trọng điểm giao dịch theo vùng') for typ in ('Count','Weight') for r in regions]
def records(rows,cols):
    return [{c['field']:v(r.get(c['field'])) if c['fmt'] else r.get(c['field']) for c in cols} for r in rows]
def build(root,delivery,run_id,sha):
    delivery.mkdir(parents=True,exist_ok=True)
    s1=root/'01_Chuan_hoa'; s2=root/'02_Ghep_du_lieu_goc'; s3=root/'03_Khuyet_tat'; s4=root/'04_Kiem_toan'; s5=root/'05_Theo_doi'
    ids=read(s1/'bank_id.csv'); raw=read(s2/'panel_raw_20.csv'); audited=read(s4/'panel_20.csv')
    regions=read(s2/'region_dictionary.csv'); long=read(s2/'branch_long_20.csv')
    defects=read(s3/'data_defects_20.csv'); outliers=read(s3/'outlier_candidates.csv'); issues=read(s4/'audit_log_20.csv')
    tasks=read(s5/'tasks_20.csv'); summary=read(s4/'summary_20.csv')[0]
    keyed=lambda r:(r['Bank_ID'],r['Year'])
    ri={keyed(r):r for r in raw}; ai={keyed(r):r for r in audited}
    assert len(ri)==len(ai)==len(raw)==len(audited)==240 and set(ri)==set(ai)
    assert len(ids)==20 and all(keyed(r) in ai for r in long)
    counts=Counter(keyed(r) for r in long); issue_counts=Counter(keyed(r) for r in issues)
    groups=defaultdict(list)
    for r in long: groups[keyed(r)].append(r)
    for r in raw:
        gg=groups[keyed(r)]; totals=[v(x['Total']) for x in gg]
        # Tổng gốc chỉ hiện khi tất cả dòng có cùng tổng; không tính lại để điền.
        r['Total_raw']=totals[0] if totals and totals[0] is not None and all(t==totals[0] for t in totals) else None
    wb=Workbook(); home=wb.active; home.title='00_Tong_quan'; dic=[]
    idcols=[spec('Bank_ID','Mã ngân hàng',width=17,group='Mã chuẩn'),spec('Aliases','Tên quy ước',width=35,group='Tên nguồn'),spec('Names_observed','Tên quan sát trong các bảng',width=65,group='Tên nguồn')]
    table(wb,'01_Ma_NH','01. Chuẩn hóa mã ngân hàng',idcols,ids,dic,freeze='B4')
    bs=branch_specs(regions)
    rawcols=KEY+[spec('Finance_Source','Vị trí BCTC nhập gốc',width=23,meaning='Tên trang và dòng Excel nguồn, không phải URL',group='Dữ liệu gốc')]+[spec(k+'_original',l,f,21,m,'Dữ liệu gốc') for k,l,f,m in FIN]+[spec('Total_raw','Tổng điểm giao dịch gốc',INT,23,'Tổng ghi trong nguồn nếu nhất quán giữa các dòng; không tính lại','Mạng lưới')]+bs
    rawcols+= [spec('GDPG_reference','GDPG tham chiếu',PCT,20,'Không thay thế giá trị gốc','Tham chiếu'),spec('CPI_reference','CPI tham chiếu',PCT,20,'Không thay thế giá trị gốc','Tham chiếu')]
    table(wb,'02_Ghep_tho','02. Ghép thô – dữ liệu gốc, chưa tính lại',rawcols,records(raw,rawcols),dic)
    dcols=KEY+[spec('Category','Loại ghi nhận',width=31,group='Khuyết tật'),spec('Field','Chỉ tiêu',width=24,group='Khuyết tật'),spec('Value','Giá trị nguồn',width=20,group='Khuyết tật'),spec('Source','Vị trí nguồn',width=33,group='Truy xuất'),spec('Detail','Chi tiết / lưu ý',width=62,group='Truy xuất'),spec('Lower','Ngưỡng dưới IQR',NUMBER,20,group='Ngoại lệ'),spec('Upper','Ngưỡng trên IQR',NUMBER,20,group='Ngoại lệ')]
    q=[dict(r,Value=v(r['Value'])) for r in defects]
    for r in outliers: q.append(dict(r,Category='Ứng viên ngoại lệ IQR',Value=v(r['Value']),Lower=v(r['Lower']),Upper=v(r['Upper']),Detail=r['Method']))
    q.sort(key=lambda r:(r['Category'] in ('Khác biệt giữa nguồn','Ứng viên ngoại lệ IQR'),r['Category'],r['Bank_ID'],r['Year']))
    for r in q: r['Year']=v(r['Year'])
    table(wb,'03_Khuyet_tat','03. Khuyết tật – lọc theo loại; chưa kết luận số liệu sai',dcols,q,dic)
    wide=[]
    for r in audited:
        k=keyed(r); g=ri[k]
        wide.append(dict(r,**{c['field']:g.get(c['field']) for c in bs},Total_raw=g['Total_raw'],Audit_count=issue_counts[k]))
    acols=KEY+calc_specs()+[spec('Total_raw','Tổng điểm giao dịch gốc',INT,24,'Tổng ghi trong nguồn; không tự điền','Mạng lưới')]+bs+[
        spec('Finance_present','Có dòng tài chính',INT,17,'1 có, 0 không','Kiểm tra'),
        spec('Branch_complete','Đủ 8 vùng / đúng số học',INT,20,'1 vượt kiểm tra hiện tại; chưa xác minh phạm vi địa lý','Kiểm tra'),
        spec('Region_rows','Số dòng vùng',INT,15,'Số dòng vùng ghi trong nguồn','Kiểm tra'),
        spec('Audit_count','Ghi nhận kiểm toán',INT,18,'Số ghi nhận, không phải số lỗi','Kiểm tra'),
        spec('Balance_Gap','Chênh lệch kế toán',MONEY,22,'Tài sản − Nợ − Vốn chủ','Kiểm tra'),
        spec('Source','Vị trí BCTC nhập gốc',width=22,meaning='Trang/dòng workbook tài chính',group='Kiểm tra'),
        spec('SD_ROA_3Y','SD ROA trượt 3 năm',PCT,20,'Độ lệch chuẩn mẫu t−2,t−1,t','Căn cứ lnZ'),
        spec('Z_score_3Y','Z-score 3 năm',NUMBER,20,'(ROA + CAP)/SD','Căn cứ lnZ'),
        spec('ROA_t_2','ROA t−2',PCT,18,'ROA tính lại hai năm trước','Căn cứ lnZ'),
        spec('ROA_t_1','ROA t−1',PCT,18,'ROA tính lại năm trước','Căn cứ lnZ'),
        spec('ROA_t','ROA t',PCT,18,'ROA năm hiện tại','Căn cứ lnZ')]
    table(wb,'04_Panel_20','04. Panel tổng hợp – ngân hàng × năm (240 dòng)',acols,records(wide,acols),dic)
    icols=KEY+[
        spec('Issue','Nội dung kiểm toán',width=58,group='Ghi nhận'),
        spec('Original','Giá trị gốc / sai lệch',width=24,meaning='Tùy Issue: giá trị gốc hoặc mức chênh lệch',group='Ghi nhận'),
        spec('Calculated','Tính lại / kỳ vọng',width=24,meaning='Tùy Issue: giá trị tính lại hoặc kỳ vọng, không phải số đã sửa',group='Ghi nhận'),
        spec('Source','Vị trí nguồn',width=24,group='Truy xuất')]
    ir=[dict(r,Year=v(r['Year']),Original=v(r['Original']),Calculated=v(r['Calculated'])) for r in issues]
    iw=table(wb,'04b_Nhat_ky','04b. Nhật ký kiểm toán – số liệu chưa xác minh',icols,ir,dic)
    for i,r in enumerate(ir,4):
        if r['Issue'].startswith(('ROA lệch','Xác minh tử số LLP')):
            for col in (4,5): iw.cell(i,col).number_format=PCT
    lcols=KEY+[spec('Region','Vùng (tên gốc)',width=33,meaning='Không tự đồng nhất các tên vùng phía Bắc',group='Mạng lưới'),spec('Count','Số điểm giao dịch',INT,20,'Số liệu nguồn','Mạng lưới'),spec('Weight','Tỷ trọng',PCT,18,'Tỷ trọng nguồn','Mạng lưới'),spec('Total','Tổng điểm giao dịch',INT,22,'Tổng ghi trong nguồn','Mạng lưới')]+calc_specs('Chỉ tiêu NH–năm lặp để tham chiếu')+[
        spec('Source','Vị trí Excel chi nhánh',width=28,group='Truy xuất'),
        spec('URL_source','Nguồn chi nhánh (bấm mở)',width=65,meaning='Thông tin/URL ghi trong nguồn, chưa xác minh tài liệu',group='Truy xuất'),
        spec('Cot_I_Trang/mục phụ lục và thuyết minh','Trang / mục báo cáo',width=48,group='Truy xuất'),
        spec('Method','Phương pháp thu thập',width=48,group='Truy xuất'),
        spec('Confidence','Mức tin cậy ghi trong nguồn',width=42,group='Truy xuất')]
    lr=[]
    for r in sorted(long,key=lambda r:(r['Bank_ID'],r['Year'],r['Region'])):
        lr.append(dict(r,**{k:ai[keyed(r)].get(k) for k,_,_,_ in CALC}))
    table(wb,'05_Theo_vung','05. Theo vùng – chỉ tiêu tài chính lặp; KHÔNG hồi quy trên các dòng vùng',lcols,records(lr,lcols),dic,freeze='D4')
    dlist=list(dic)
    table(wb,'06_Tu_dien','06. Từ điển cột – tên kỹ thuật, ý nghĩa, cách đọc',[
        spec('Sheet','Trang tính',width=24,group='Tra cứu'),spec('Header','Tiêu đề cột',width=34,group='Tra cứu'),
        spec('Field','Tên kỹ thuật',width=36,group='Tra cứu'),spec('Meaning','Ý nghĩa / giới hạn',width=69,group='Định nghĩa'),
        spec('Format','Định dạng',width=26,group='Định nghĩa')],dlist,[],freeze='B4')
    home.append(['DỮ LIỆU NGHIÊN CỨU | 20 NGÂN HÀNG']); home.merge_cells('A1:D1')
    home.append(['Giai đoạn 2013–2024 • Bản kiểm toán, chưa tiền xử lý']);home.merge_cells('A2:D2')
    home.append(['Chỉ tiêu','Kết quả','Chỉ tiêu','Kết quả'])
    home.append(['Ngân hàng',len(ids),'Quan sát mục tiêu',len(raw)])
    home.append(['Có dòng tài chính',int(summary['Finance']),'Có dòng chi nhánh',int(summary['Branches'])])
    home.append(['Khớp đủ 8 vùng',int(summary['Matched_complete']),'Có lnZ và đủ chi nhánh',int(summary['lnZ_and_branches'])])
    home.append(['lnZ tính được',int(summary['lnZ_available']),'Ghi nhận kiểm toán',len(issues)])
    home.append(['Dòng vùng hiện có',len(long),'Đầu việc xác minh',len(tasks)])
    home.append(['Khác biệt số học giữa nguồn',sum(r['Category']=='Khác biệt giữa nguồn' for r in defects),'Ứng viên ngoại lệ IQR',len(outliers)])
    home.append([''])
    home.append(['Trang tính','Nội dung – thứ tự đọc']);home.merge_cells(start_row=11,start_column=2,end_row=11,end_column=4)
    descriptions=[
      ('01_Ma_NH','Danh mục mã chuẩn của 20 ngân hàng.'),
      ('02_Ghep_tho','Bảng ghép gốc 240 dòng; số lượng và tỷ trọng từng vùng; không sửa giá trị.'),
      ('03_Khuyet_tat','Các ghi nhận cấu trúc, khác biệt số học và ứng viên ngoại lệ; lọc theo loại.'),
      ('04_Panel_20','BẢNG CHÍNH: một dòng ngân hàng–năm, chỉ tiêu tài chính và mạng lưới theo tên vùng.'),
      ('04b_Nhat_ky','Chi tiết ghi nhận kiểm toán và vị trí số liệu nguồn.'),
      ('05_Theo_vung','Dòng ngân hàng–năm–vùng hiện có; chỉ tiêu tài chính lặp để tham chiếu, không hồi quy trên dòng vùng.'),
      ('06_Tu_dien','Giải thích tên cột, công thức ứng viên, định dạng và giới hạn sử dụng.')]
    for n,desc in descriptions:
        home.append([n,desc]); home.merge_cells(start_row=home.max_row,start_column=2,end_row=home.max_row,end_column=4)
    home.append([''])
    warnings=[
      ('Phân vùng','Có '+str(len(regions))+' tên vùng nguyên gốc. Đông Bắc Bộ và Trung du và miền núi phía Bắc giữ riêng; chưa xác minh phạm vi tỉnh. Ô trống không phải số 0.'),
      ('Chỉ tiêu','lnZ, LLP và các chỉ tiêu tính lại là ứng viên. NPL gốc chưa xác minh. Số tiền gốc chưa xác nhận toàn bộ đơn vị; không tự quy đổi.'),
      ('Khuyết tật','Khác biệt giữa Sheet2 và Tổng hợp là chênh lệch số học chưa phân loại; không phải số lỗi. IQR chỉ là tín hiệu.'),
      ('Theo dõi','Mở file 02_Theo_doi_xac_minh.xlsx để nhập kết quả; lưu bản đã điền tại audit/review.xlsx nếu cần bảo toàn tiến độ.'),
      ('Lưu trữ','03_Chi_tiet_ky_thuat.zip chứa CSV, README, nhật ký và toàn bộ trường gốc theo từng bước. Không cần mở khi đọc bảng chính.'),
      ('Trạng thái','Chưa đối chiếu toàn bộ BCTC/BCTN, chưa tiền xử lý, chưa ghép khí hậu, chưa hồi quy.'),
      ('Phiên bản',f'GitHub run {run_id} | Commit {sha}')]
    for a,b in warnings:
        home.append([a,b]);home.merge_cells(start_row=home.max_row,start_column=2,end_row=home.max_row,end_column=4)
    for row in home:
        for c in row:
            c.font=Font(name='Times New Roman',size=13,bold=c.row in (1,3,11),color=WHITE if c.row in (1,3,11) else INK)
            c.alignment=Alignment(vertical='center',wrap_text=True)
            if c.row in (1,3,11): c.fill=PatternFill('solid',fgColor=NAVY)
            elif 4<=c.row<=9: c.fill=PatternFill('solid',fgColor=LIGHT)
        home.row_dimensions[row[0].row].height=34 if row[0].row<=11 else 46
    for i,(name,_) in enumerate(descriptions,12): nav(home.cell(i,1),name)
    for col,width in [('A',34),('B',24),('C',35),('D',24)]: home.column_dimensions[col].width=width
    home.sheet_view.showGridLines=False; home.freeze_panes='A4'
    # Mở bảng tổng quan trước, không đặt workbook dài làm mặc định.
    main=delivery/'01_Du_lieu_20_ngan_hang.xlsx'; wb.save(main)
    check=load_workbook(main,read_only=False)
    assert check['04_Panel_20'].max_row==243 and check['02_Ghep_tho'].max_row==243
    assert check['05_Theo_vung'].max_row==len(long)+3
    assert check['04b_Nhat_ky'].max_row==len(issues)+3
    assert check['00_Tong_quan']['A15'].hyperlink.location=="'04_Panel_20'!A1"
    check.close()
    shutil.copyfile(s5/'Theo_doi_xu_ly_20_ngan_hang.xlsx',delivery/'02_Theo_doi_xac_minh.xlsx')
    with zipfile.ZipFile(delivery/'03_Chi_tiet_ky_thuat.zip','w',zipfile.ZIP_DEFLATED) as z:
        for p in sorted(root.rglob('*')):
            if p.is_file() and p.suffix.lower()!='.xlsx':
                z.write(p,p.relative_to(root))
    print(f'Bản gọn: 2 workbook + 1 ZIP; {len(raw)} dòng panel, {len(long)} dòng vùng, {len(issues)} ghi nhận kiểm toán; {len(regions)} tên vùng.',flush=True)
if __name__=='__main__':
    ap=argparse.ArgumentParser();ap.add_argument('--root',type=Path,default=Path('outputs'));ap.add_argument('--delivery',type=Path,default=Path('delivery'));ap.add_argument('--run-id',default='local');ap.add_argument('--sha',default='local')
    a=ap.parse_args();build(a.root,a.delivery,a.run_id,a.sha)
