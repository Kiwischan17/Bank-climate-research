"""Tính tài chính từ dữ liệu đã có, không tra BCTC hoặc điền khống."""
import math, statistics, re
from pathlib import Path
from collections import Counter
from openpyxl import load_workbook
from plain_delivery import read,num,write_sheet,verified_save,PCT,DEC,MONEY
from verified_corrections import apply_verified

# BCTC hợp nhất đã kiểm toán VPBank 2015, BCĐKT tr. 60–61, triệu đồng / 1000.
VPB2015_SOURCE="https://www.vpbank.com.vn/-/media/vpbank-latest/5nha-dau-tu/dai-hoi-co-dong/nam-2016/thong-tin-dai-hoi-dong-co-dong-thuong-nien-vpbank-2016/bao-cao-thuong-nien-nam-2015.pdf"
VPB2015_CORRECTION={'Assets':193876.428,'Equity':13388.922,'Liabilities':180487.506}

def ratio(a,b):
    return a/b if a is not None and b is not None and b>0 else None

def calculate(raw):
    data={}
    for r in raw:
        k=(r['Bank_ID'],int(r['Year']))
        d=dict(r); d['Year']=k[1]
        for f in ['Assets','Equity','Liabilities','Profit','Loans','Deposits','Provision']:
            d[f]=num(r.get(f+'_original')) if k[1]<2024 else None
        d['Unit_note']='Đơn vị Sheet2 giả định tỷ đồng; không xác minh ngoài'
        if k[1]==2024:
            d['Unit_note']='Không có dữ liệu hoặc chưa suy ra được đơn vị'
            # BID: chuỗi nhóm hàng nghìn, kiểm tra chéo SIZE gốc.
            a=r.get('Assets_original','')
            size=num(r.get('SIZE_original'))
            if k[0]=='BID' and re.fullmatch(r'\d{1,3}(,\d{3})+',a or ''):
                v=int(a.replace(',',''))
                if size is not None and abs(math.log(v)-size)<.02:
                    d['Assets']=v; d['Unit_note']='BID 2024: bỏ dấu phân nhóm hàng nghìn; khớp SIZE gốc'
            # VPB: hệ số 1000 được kiểm tra bằng SIZE và CG gốc, không phải xác minh BCTC.
            if k[0]=='VPB':
                vals={f:num(r.get(f+'_original')) for f in ['Assets','Equity','Liabilities','Profit','Loans','Deposits','Provision']}
                prev=data.get((k[0],2023))
                cg=num(r.get('CG_original'),True)
                if prev and all(v is not None for v in vals.values()) and vals['Assets']>0 and size is not None and cg is not None and prev['Loans'] and abs(math.log(vals['Assets']*1000)-size)<.02 and abs(vals['Loans']*1000/prev['Loans']-1-cg)<.0001:
                    d.update({f:v*1000 for f,v in vals.items()})
                    d['Unit_note']='VPB 2024: x1000 suy ra từ SIZE và CG gốc; chưa xác minh BCTC'
        apply_verified(d,k)
        data[k]=d
    for (b,y),d in data.items():
        prev=data.get((b,y-1),{})
        a=d['Assets']; pa=prev.get('Assets')
        d['ROA_avg']=ratio(d['Profit'],(a+pa)/2 if a is not None and pa is not None and a>0 and pa>0 else None)
        d['ROA_end']=ratio(d['Profit'],a)
        d['ROA_source']=num(d.get('ROA_original'),True)
        if b=='SSB' and 2013<=y<=2020:
            assert d['ROA_source'] is not None and abs(d['ROA_source']-ratio(d['Profit'],d['Equity']))<1e-10
            d['ROA_source']=None
            d['Unit_note']+='; ROA gốc sai mẫu số (LNST/vốn chủ), không dùng cho độ vững nguồn.'
        d['CAP']=ratio(d['Equity'],a)
        d['LLP_proxy']=ratio(d['Provision'],d['Assets'])
        n=num(d.get('NPL_original'),True)
        d['NPL']=n if n is not None and 0<=n<=1 else None
        d['SIZE']=math.log(a) if a is not None and a>0 else None
        d['LDR']=ratio(d['Loans'],d['Deposits'])
        cg=ratio(d['Loans'],prev.get('Loans'))
        d['CG']=cg-1 if cg is not None else None
        d['GDPG']=num(d.get('GDPG_reference'),True)
        d['CPI']=num(d.get('CPI_reference'),True)
        d['Balance_Gap']=a-d['Liabilities']-d['Equity'] if None not in (a,d['Liabilities'],d['Equity']) else None
    for (b,y),d in data.items():
        for f,suffix in [('ROA_avg','avg'),('ROA_end','end'),('ROA_source','source')]:
            h=[data.get((b,t),{}).get(f) for t in range(y-2,y+1)]
            sd=statistics.stdev(h) if None not in h else None
            z=ratio(h[-1]+d['CAP'],sd) if h[-1] is not None and d['CAP'] is not None else None
            d['SD_'+suffix]=sd;d['Z_'+suffix]=z
            d['lnZ_'+suffix]=math.log(z) if z is not None and z>0 else None
    return data

def main():
    root=Path('outputs');delivery=Path('delivery')
    raw=read(root/'02_Ghep_du_lieu_goc/panel_raw_19.csv')
    data=calculate(sorted(raw,key=lambda r:(r['Bank_ID'],int(r['Year']))))
    branch=read(root/'02_Ghep_du_lieu_goc/branch_long_19.csv')
    old=read(root/'04_Kiem_toan/panel_19.csv')
    audit={(r['Bank_ID'],int(r['Year'])):r for r in old}
    assert len(data)==228
    wb=load_workbook(delivery/'01_Ghep_du_lieu.xlsx')
    oldws=wb['Panel_19'];oldws.title='Panel_kiem_toan_cu'
    # Giữ số lượng và tỷ trọng vùng ở bảng mới, cùng thứ tự cột như bảng đã xuất.
    oldhead=[c.value for c in oldws[1]]
    bcols=[h for h in oldhead if h=='Tong_diem_giao_dich' or h.startswith(('SL | ','TL | '))]
    oldrows={(r[0],r[1]):dict(zip(oldhead,r)) for r in oldws.iter_rows(min_row=2,values_only=True)}
    fields=['lnZ_avg','ROA_avg','CAP','LLP_proxy','NPL','SIZE','LDR','CG','GDPG','CPI','Assets','Liabilities','Equity','Profit','Loans','Deposits','Provision','SD_avg','Z_avg','ROA_end','lnZ_end','ROA_source','lnZ_source']
    headers=['Bank_ID','Year']+fields+bcols+['Du_bien_tai_chinh_chinh','Du_mang_luoi','Ghi_chu_du_lieu','Nguon_tai_chinh']
    primary=['lnZ_avg','LLP_proxy','SIZE','LDR','CG']
    rows=[]; counts=Counter()
    for k,d in sorted(data.items()):
        missing=[f for f in primary if d[f] is None]
        complete=not missing
        counts['complete']+=int(complete)
        counts['complete_with_branch']+=int(complete and audit[k]['Branch_complete']=='1')
        for f in fields:counts[f]+=int(d[f] is not None)
        note=[d['Unit_note']]
        if d['Provision'] is not None:note.append('LLP đại diện: bản chất khoản dự phòng chưa xác minh')
        if missing:note.append('Thiếu: '+', '.join(missing))
        if d['Balance_Gap'] is not None and d['Assets']>0 and abs(d['Balance_Gap'])>max(2,.001*d['Assets']):note.append('Chênh phương trình kế toán; giữ số gốc')
        rows.append([*k,*[d[f] for f in fields],*[oldrows[k][f] for f in bcols],int(complete),int(audit[k]['Branch_complete']),'; '.join(note),d.get('Finance_Source')])
    pct={'ROA_avg','ROA_end','ROA_source','CAP','LLP_proxy','NPL','LDR','CG','GDPG','CPI','SD_avg'}
    fmt={f:PCT if f in pct or f.startswith('TL | ') else MONEY if f in ['Assets','Liabilities','Equity','Profit','Loans','Deposits','Provision'] else DEC for f in fields+bcols}
    ws=write_sheet(wb,'Panel_19',headers,rows,fmt,{'Ghi_chu_du_lieu':85,'Nguon_tai_chinh':26})
    wb.move_sheet(ws,offset=-wb.index(ws));wb.active=0
    verified_save(wb,delivery/'01_Ghep_du_lieu.xlsx',{'Panel_19':228,'Theo_vung':len(branch)})
    # So sánh giá trị gốc và các công thức mới trong hồ sơ chi tiết.
    wb=load_workbook(delivery/'03_Chi_tiet_tung_buoc.xlsx')
    h=['Bank_ID','Year','ROA_original','ROA_avg','ROA_end','CAP_original','CAP','SD_original','SD_avg','Z_original','Z_avg','lnZ_original','lnZ_avg','LLP_original','LLP_proxy','NPL_original','NPL','SIZE_original','SIZE','LDR_original','LDR','CG_original','CG','Balance_Gap','Unit_note']
    rows=[]
    for k,d in sorted(data.items()):
        z=num(d.get('Z_original'))
        vals=[]
        for f in h[2:]:
            if f=='lnZ_original':v=math.log(z) if z is not None and z>0 else None
            elif f.endswith('_original'):v=num(d.get(f),True) if f!='SD_original' else d.get(f)
            else:v=d.get(f)
            vals.append(v)
        rows.append([*k,*vals])
    f={x:PCT for x in h if x.removesuffix('_original') in pct or x in ['ROA_original','LLP_original']}
    write_sheet(wb,'So_sanh_Goc_Tinh_lai',h,rows,f,{'Unit_note':75})
    verified_save(wb,delivery/'03_Chi_tiet_tung_buoc.xlsx',{'So_sanh_Goc_Tinh_lai':228})
    note=delivery/'04_NOTE.md'
    pre=f"""# Quyết định mới: tính trên số liệu sẵn có, không rà soát BCTC
Hiệu chỉnh có nguồn: VPB 2015, HDB 2014–2015/2020, MBB 2014/2022–2023, STB 2014–2016 và VCB 2023; xem Nhat_ky_hieu_chinh trong workbook tài chính đầy đủ. ROA nguồn SSB 2013–2020 sai mẫu số nên loại khỏi độ vững nguồn. Giữ nguyên các giá trị gốc; tính lại chuỗi chỉ tiêu liên quan.\nBảng sử dụng hiện tại: 01_Ghep_du_lieu.xlsx → Panel_19. Panel_kiem_toan_cu và 02_Kiem_tra.xlsx là hồ sơ kiểm toán trước đó, không phải danh sách bắt buộc rà BCTC. Không tuyên bố dữ liệu đã được xác minh độc lập.
- ROA chính = LNST/tài sản bình quân đầu và cuối năm; không trộn ROA gốc vào chuỗi chính. Thiếu 2012 nên ROA chính từ 2014, lnZ từ 2016. SD mẫu trượt 3 năm; CAP = vốn chủ/tài sản cuối năm; lnZ chỉ khi Z dương và SD dương.
- ROA_end, lnZ_end và ROA_source, lnZ_source là phương án độ vững; lnZ_source vẫn tính SD mới từ ROA gốc, không dùng Z cũ.
- LLP_proxy = khoản dự phòng sẵn có/tổng tài sản; chưa xác nhận tử số là chi phí trong kỳ, không gọi là LLP đã xác minh. NPL dùng tỷ lệ có sẵn; SIZE, LDR, CG tính từ số tiền nguồn; GDPG/CPI giữ nguồn tham chiếu. Không điền thiếu, không winsorize.
- VPB 2024: nhân 1000 theo đối chiếu SIZE và CG trong file, không xác minh BCTC. BID 2024: chuẩn hóa dấu phân nhóm hàng nghìn có kiểm tra SIZE. Các năm 2024 còn thiếu không tự điền. Đơn vị Sheet2 giả định tỷ đồng.
- Số dòng có lnZ chính: {counts['lnZ_avg']}; lnZ dùng ROA cuối kỳ: {counts['lnZ_end']}; lnZ dùng ROA gốc: {counts['lnZ_source']}; LLP đại diện: {counts['LLP_proxy']}; đủ biến tài chính chính: {counts['complete']}; đủ thêm mạng lưới số học: {counts['complete_with_branch']}. Chưa có dữ liệu khí hậu, không phải số dòng sẵn sàng chạy hồi quy.
- So sánh từng giá trị: 03_Chi_tiet_tung_buoc.xlsx → So_sanh_Goc_Tinh_lai. Giữ nguyên số liệu nguồn và chênh lệch đã ghi nhận.

---

"""
    note.write_text(pre+note.read_text(encoding='utf-8'),encoding='utf-8')
    print('TÍNH TỪ SỐ LIỆU HIỆN CÓ:',dict(counts),flush=True)
if __name__=='__main__':main()
