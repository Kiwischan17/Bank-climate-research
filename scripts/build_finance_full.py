"""Xuất đủ 24 chỉ tiêu tài chính; tái sử dụng phương pháp và biến v17."""
import argparse
from pathlib import Path
from openpyxl import Workbook,load_workbook
from openpyxl.styles import Alignment
from build_final import model_rows,key,fingerprint
from finance_available import calculate
from verified_corrections import audit_rows,AUDIT_HEADER,CORRECTIONS
from plain_delivery import read,num,write_sheet,verified_save,PCT,DEC,MONEY

MODEL=['Bank_ID','Year','lnZ','LLP_TA_proxy','SIZE','LDR','CG','NPL','GDPG','CPI']
ROB=['lnZ_end','lnZ_source','LLP_Loans_proxy']
PART=['ROA_avg','CAP','SD_avg','Z_avg','ROA_end','ROA_source']
MONEY_FIELDS=['Assets','Liabilities','Equity','Profit','Loans','Deposits','Provision']
FULL=MODEL+ROB+PART+MONEY_FIELDS+['Finance_Source','Unit_note']
ORIG=['Bank_ID','Year','Finance_Source','Bank_Name_original']+[f+'_original' for f in 'NPL LDR Z SIZE Big4 Bank_Age Leverage LLP CG CAR NIM CIR ROE ROA DEPTA CAP Equity_Loans Loans_Assets Assets Provision Loans Liabilities Deposits Equity Profit CPI GDPG SD Operating_Expense Total_Income P_E Exchange'.split()]
DEFS=[
('lnZ','Phụ thuộc chính','ln[(ROA_avg + CAP)/SD_avg]; SD>0, Z>0.','Đúng hướng đo lường ổn định ngân hàng; SD 3 năm theo thuyết minh.'),
('LLP_TA_proxy','Trung gian chính','Provision / Assets cuối năm; tính lại toàn mẫu.','Mục tiêu đo số dư dự phòng cho vay/tài sản (LLR); chưa xác minh toàn mẫu, không diễn giải là chi phí.'),
('SIZE','Kiểm soát','ln(Assets); giả định tỷ đồng.','Quy mô ngân hàng.'),
('LDR','Kiểm soát','Loans / Deposits.','Cấu trúc cho vay và huy động.'),
('CG','Kiểm soát','Loans_t / Loans_(t−1) − 1.','Tăng trưởng danh mục tín dụng.'),
('NPL','Phân tích mở rộng','Tỷ lệ nợ xấu gốc hợp lệ trong [0,1].','Chất lượng tín dụng; kiểm định H4.'),
('GDPG','Vĩ mô dự phòng','Tăng trưởng GDP thực hằng năm; nguồn tham chiếu WDI.','Không ước lượng riêng cùng đầy đủ FE năm.'),
('CPI','Vĩ mô dự phòng','Tăng CPI bình quân hằng năm; nguồn tham chiếu FRED.','Không ước lượng riêng cùng đầy đủ FE năm.'),
('lnZ_end','Độ vững','lnZ với ROA_end và SD mẫu 3 năm từ ROA_end.','Thay thế lnZ chính; không đưa đồng thời.'),
('lnZ_source','Độ vững','lnZ với ROA_source và SD mẫu 3 năm từ ROA_source.','Thay thế lnZ chính; không đưa đồng thời.'),
('LLP_Loans_proxy','Độ vững','Provision / Loans.','Thay thế tỷ lệ dự phòng trên tài sản.'),
('ROA_avg','Thành phần lnZ','Profit / [(Assets_t + Assets_(t−1))/2].','ROA chính; không kiểm soát thêm trong mô hình lnZ.'),
('CAP','Thành phần lnZ','Equity / Assets cuối năm.','Tỷ lệ vốn chủ sở hữu, không phải CAR.'),
('SD_avg','Thành phần lnZ','SD mẫu của ROA_avg tại t−2, t−1, t.','Đo biến động lợi nhuận theo thời gian.'),
('Z_avg','Thành phần lnZ','(ROA_avg + CAP) / SD_avg.','Chỉ số trước khi lấy log.'),
('ROA_end','Thành phần độ vững','Profit / Assets cuối năm.','Dùng tính lnZ_end.'),
('ROA_source','Thành phần độ vững','ROA có sẵn trong bảng gốc, trừ SSB 2013–2020 sai mẫu số.','Dùng tính lnZ_source.'),
('Assets','Khoản mục đầu vào','Tổng tài sản cuối kỳ.','SIZE, CAP, ROA, LLP.'),
('Liabilities','Khoản mục đầu vào','Tổng nợ phải trả.','Đối chiếu kế toán; không đưa vào hồi quy chính.'),
('Equity','Khoản mục đầu vào','Vốn chủ sở hữu cuối kỳ.','CAP.'),
('Profit','Khoản mục đầu vào','Lợi nhuận sau thuế trong năm.','ROA.'),
('Loans','Khoản mục đầu vào','Dư nợ tín dụng theo nguồn.','LDR, CG, LLP độ vững.'),
('Deposits','Khoản mục đầu vào','Tiền gửi khách hàng.','LDR.'),
('Provision','Khoản mục đầu vào','Khoản dự phòng theo nguồn.','LLP; chưa xác nhận chi phí trong kỳ hay số dư.')]
PCTS={'LLP_TA_proxy','LDR','CG','NPL','GDPG','CPI','LLP_Loans_proxy','ROA_avg','CAP','SD_avg','ROA_end','ROA_source'}
FORMATS={f:PCT if f in PCTS else MONEY if f in MONEY_FIELDS else DEC for f in FULL[2:-2]}
def expanded(raw):
    data=calculate(sorted(raw,key=key))
    main,rob=model_rows(data)
    models=[r[:3]+r[5:] for r in main]
    full=[];original=[]
    for m,r in zip(models,rob):
        k=tuple(m[:2]);d=data[k]
        assert list(k)==r[:2]
        full.append(m+r[2:]+[d[f] for f in PART+MONEY_FIELDS]+[d.get('Finance_Source'),d['Unit_note']])
        orig=[*k,d.get('Finance_Source'),d.get('Bank_Name_original')]
        for f in ORIG[4:]:
            v=d.get(f); n=num(v,True)
            orig.append(n if n is not None else v or None)
        original.append(orig)
    return models,full,original
def main():
    ap=argparse.ArgumentParser()
    ap.add_argument('--root',type=Path,default=Path('outputs'))
    ap.add_argument('--out',type=Path,default=Path('final/DATA_TAI_CHINH_DAY_DU_19_NGAN_HANG.xlsx'))
    ap.add_argument('--final',type=Path,default=Path('final/DATA_FINAL_19_NGAN_HANG.xlsx'))
    args=ap.parse_args()
    models,full,original=expanded(read(args.root/'02_Ghep_du_lieu_goc/panel_raw_19.csv'))
    assert len(models)==len(full)==len(original)==228
    assert len(FULL)-4==24 and len(DEFS)==24
    counts={f:sum(r[i] not in (None,'') for r in full) for i,f in enumerate(FULL)}
    n_complete=sum(all(r[i] is not None for i in (2,3,4,5,6)) for r in models)
    # Đối chiếu tất cả giá trị cốt lõi với workbook final vừa tạo, không chỉ kiểm số dòng.
    ref=load_workbook(args.final,read_only=True,data_only=True)
    refmain=[list(r[:3])+list(r[5:]) for r in ref['Data_final'].iter_rows(values_only=True)]
    refrob=[list(r) for r in ref['Do_vung'].iter_rows(values_only=True)]
    assert fingerprint([MODEL]+models)==fingerprint(refmain)
    assert fingerprint([['Bank_ID','Year']+ROB]+[r[:2]+r[10:13] for r in full])==fingerprint(refrob)
    ref.close()
    dictionary=[[f,g,formula,counts[f],note] for f,g,formula,note in DEFS]
    dictionary += [
      ['Bank_ID, Year','Khóa','19 ngân hàng; 2013–2024; 228 dòng.',228,'Một dòng ngân hàng–năm.'],
      ['Finance_Source, Unit_note','Truy xuất','Vị trí nguồn và giả định đơn vị.',None,'Không phải biến hồi quy.'],
      ['Goc_tham_chieu','Nguồn gốc','Giữ các chỉ tiêu gốc; gồm cả CAR, NIM, CIR, ROE, Big4, Bank_Age, Leverage, P/E…',None,'Chỉ tham khảo; không mặc định đưa vào mô hình.'],
      ['Mẫu chính','Độ phủ',f'{n_complete} dòng đủ lnZ, LLP, SIZE, LDR, CG; chưa ghép khí hậu.',n_complete,'Không phải mẫu hồi quy cuối cùng.'],
      ['Quy ước','Đơn vị','Tỷ lệ lưu dạng thập phân, hiển thị %. Tiền giả định tỷ đồng.',None,'Ô trống = thiếu; không điền 0 hoặc winsorize.'],
      ['Nguồn dữ liệu','Truy xuất','panel_raw_19.csv do pipeline tạo; giữ phương pháp v17, loại SHBVN.',None,'https://github.com/Kiwischan17/Bank-climate-research/actions'],
      ['GDPG','Nguồn tham chiếu','https://data.worldbank.org/indicator/NY.GDP.MKTP.KD.ZG?locations=VN',None,None],
      ['CPI','Nguồn tham chiếu','https://fred.stlouisfed.org/data/FPCPITOTLZGVNM',None,None],
      ['Hạn chế','Chưa xác minh BCTC','VPB 2024 ×1000 suy ra từ SIZE/CG; BID 2024 bỏ dấu phân nhóm; giữ chênh lệch nguồn.',None,'LLP vẫn là proxy; không tự kết luận tử số.']]
    wb=Workbook()
    write_sheet(wb,'Bien_mo_hinh',MODEL,models,FORMATS,first=True)
    write_sheet(wb,'Tai_chinh_day_du',FULL,full,FORMATS,{'Unit_note':75,'Finance_Source':25})
    # Chỉ định dạng các tỷ lệ nguồn rõ nghĩa; không sửa nội dung nguồn, kể cả SD đáng nghi.
    origpct={f+'_original':PCT for f in 'NPL LDR Leverage LLP CG CAR NIM CIR ROE ROA DEPTA CAP Equity_Loans Loans_Assets CPI GDPG'.split()}
    write_sheet(wb,'Goc_tham_chieu',ORIG,original,origpct)
    ws=write_sheet(wb,'Tu_dien',['Cột','Nhóm','Công thức / định nghĩa','Số dòng có số liệu','Vai trò / lưu ý'],dictionary,widths={'Cột':30,'Nhóm':29,'Công thức / định nghĩa':72,'Số dòng có số liệu':23,'Vai trò / lưu ý':65})
    for row in ws.iter_rows(min_row=2):
        for c in row:c.alignment=Alignment(vertical='center',wrap_text=True)
        ws.row_dimensions[row[0].row].height=48
    args.out.parent.mkdir(parents=True,exist_ok=True)
    data=calculate(sorted(read(args.root/'02_Ghep_du_lieu_goc/panel_raw_19.csv'),key=key))
    fixes=audit_rows(data)
    wsfix=write_sheet(wb,'Nhat_ky_hieu_chinh',AUDIT_HEADER,fixes,widths={'Căn cứ':90,'Nguồn':70,'Chỉ tiêu':25})
    for row in wsfix.iter_rows(min_row=2):
        row[7].alignment=Alignment(vertical='center',wrap_text=True)
        wsfix.row_dimensions[row[0].row].height=42
    gaps=[(k,d['Balance_Gap']) for k,d in data.items() if d['Balance_Gap'] is not None and d['Assets']>0 and abs(d['Balance_Gap'])>max(2,.001*d['Assets'])]
    print('BALANCE_REMAINING',gaps,flush=True)
    assert not gaps, 'Còn lệch cân đối vượt ngưỡng kiểm tra; cần rà lại'
    print('CORRECTION_CHECK',len(CORRECTIONS),'bank-years; fields/ROA flags',len(fixes),flush=True)
    verified_save(wb,args.out,{'Nhat_ky_hieu_chinh':len(fixes),'Bien_mo_hinh':228,'Tai_chinh_day_du':228,'Goc_tham_chieu':228,'Tu_dien':len(dictionary)})
    chk=load_workbook(args.out,read_only=True,data_only=True)
    for name in ('Bien_mo_hinh','Tai_chinh_day_du','Goc_tham_chieu'):
        print('FULL_SHA12',name,fingerprint(chk[name].iter_rows(values_only=True)),flush=True)
    chk.close()
    print('FULL_COUNTS',counts,'FINANCE_COMPLETE',n_complete,flush=True)
    print('FULL_CHECK: 24 chỉ tiêu; mô hình và độ vững khớp DATA FINAL; không có ô lỗi.',flush=True)
    note=['# NOTE – Dữ liệu tài chính đầy đủ (mẫu 19 ngân hàng)','',
          'Phạm vi: 19 ngân hàng × 12 năm (2013–2024), 228 dòng mục tiêu. Loại SHBVN theo quyết định nhóm, giữ SHB. Tính từ số liệu sẵn có, đối chiếu có mục tiêu các lỗi trọng yếu; không rà soát toàn bộ BCTC.','',
          '## Cấu trúc bộ hồ sơ','',
          '- DATA_FINAL_19_NGAN_HANG.xlsx: bảng mô hình có hai cột khí hậu chờ ghép, độ vững, mạng lưới theo vùng, từ điển.',
          '- DATA_TAI_CHINH_DAY_DU_19_NGAN_HANG.xlsx: Bien_mo_hinh (8 biến tài chính/vĩ mô), Tai_chinh_day_du (24 chỉ tiêu), Goc_tham_chieu (chỉ tiêu nguồn), Tu_dien.',
          '- MA_NGUON_GVHD.zip: mã nguồn, kiểm thử, README. Dữ liệu đầu vào được lưu riêng trong repository; cung cấp quyền truy cập hoặc bản đầu vào được phép chia sẻ để tái lập.','',
          '## 24 chỉ tiêu: công thức, vai trò và độ phủ','',
          '| Biến | Nhóm | Công thức/định nghĩa | Số dòng | Vai trò/lưu ý |','|---|---|---|---:|---|']
    note += [f'| {f} | {g} | {formula} | {counts[f]} | {why} |' for f,g,formula,why in DEFS]
    note += ['', '## Mô hình và giới hạn','',
             '- H1: lnZ theo phơi nhiễm mưa cực đoan và hạn hán trễ một năm, SIZE, LDR, CG và hiệu ứng cố định ngân hàng/năm.',
             '- H2–H3: LLP_TA_proxy là biến trung gian; H4: NPL là biến kết quả bổ trợ. Các biến độ vững dùng thay thế, không đưa đồng thời.',
             '- GDPG, CPI quốc gia bị hấp thụ bởi đầy đủ hiệu ứng cố định năm.',
             f'- {n_complete} dòng đủ biến tài chính chính; lnZ chính {counts["lnZ"]} dòng, hai phương án lnZ độ vững {counts["lnZ_end"]}/{counts["lnZ_source"]} dòng. Chưa ghép khí hậu, chưa phải mẫu hồi quy.',
             '- ROA bình quân và SD mẫu trượt ba năm: lnZ chính từ 2016; thiếu dữ liệu 2024. LLP tính lại đồng nhất dự phòng/tài sản; 11 dòng OCB sai công thức nguồn được sửa bằng phép chia này.',
             '- Tử số hướng đến số dư dự phòng cho vay (LLR); chưa xác minh toàn mẫu nên giữ tên LLP_TA_proxy để tương thích. Diễn giải kênh dự phòng tồn lượng, không gọi là chi phí phát sinh; dấu tác động trung gian không được mặc định.',
             '- VPB 2024 ×1000 theo SIZE/CG; BID 2024 bỏ dấu phân nhóm hàng nghìn; đơn vị giả định tỷ đồng. Hiệu chỉnh có nguồn theo nhật ký; không điền thiếu hoặc winsorize.',
             '- VPB 2015: Assets 193876.428, Equity 13388.922, Liabilities 180487.506 tỷ đồng; hiệu chỉnh có căn cứ, giữ dữ liệu gốc. Nguồn: https://www.vpbank.com.vn/-/media/vpbank-latest/5nha-dau-tu/dai-hoi-co-dong/nam-2016/thong-tin-dai-hoi-dong-co-dong-thuong-nien-vpbank-2016/bao-cao-thuong-nien-nam-2015.pdf (tr. 60–61).',
             '- Hai biến khí hậu chưa có dữ liệu; phạm vi vùng phải thống nhất trước khi ghép.','',
             '## Tái lập','',
             'Xem README.md. Mã build_finance_full.py dùng lại finance_available.py và build_final.py, kiểm tra các biến mô hình/độ vững khớp bảng final.']
    note += ['', '## Nhật ký hiệu chỉnh có căn cứ', '', '| NH | Năm | Chỉ tiêu | Gốc | Mới | Căn cứ / nguồn |','|---|---:|---|---:|---:|---|']
    note += [f'| {r[0]} | {r[1]} | {r[3]} | {r[4]} | {r[5] if r[5] is not None else "Thiếu"} | {r[7]} {r[8]} |' for r in fixes]
    note += ['', 'Chỉ tiêu ROA nguồn SSB sai mẫu số bị loại khỏi phương án độ vững nguồn, không xóa quan sát khỏi mô hình chính. Không còn lệch cân đối vượt ngưỡng 0,1% tài sản hoặc 2 tỷ trong các dòng đủ dữ liệu. NPL/LLP, phạm vi dư nợ và dữ liệu năm 2024 chưa được xác minh toàn bộ; giữ các giới hạn, không khẳng định dữ liệu đã kiểm toán độc lập.']
    (args.out.parent/'NOTE_TAI_CHINH_DAY_DU.md').write_text('\n'.join(note)+'\n',encoding='utf-8')
if __name__=='__main__':main()
