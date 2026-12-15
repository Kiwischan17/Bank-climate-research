"""Tạo bảng tài chính final theo phương án nhóm chốt; chưa ghép khí hậu."""
import argparse, hashlib, json, math
from pathlib import Path
from collections import Counter
from openpyxl import Workbook, load_workbook
from finance_available import calculate, ratio
from plain_delivery import read, num, write_sheet, verified_save, PCT, DEC

HEAD=['Bank_ID','Year','lnZ','FloodExposure_lag1','DroughtExposure_lag1','LLP_TA_proxy','SIZE','LDR','CG','NPL','GDPG','CPI']
ROB=['Bank_ID','Year','lnZ_end','lnZ_source','LLP_Loans_proxy']
REG=['Bank_ID','Year','Region','Count','Weight','Total','Source','URL_source']
def key(r): return r['Bank_ID'],int(r['Year'])
def model_rows(data):
    main=[]; robust=[]
    for k,d in sorted(data.items()):
        # Không dùng LLP_original: OCB và các công thức sai nguồn cần đồng nhất.
        llp=ratio(d['Provision'],d['Assets'])
        main.append([*k,d['lnZ_avg'],None,None,llp,d['SIZE'],d['LDR'],d['CG'],d['NPL'],d['GDPG'],d['CPI']])
        robust.append([*k,d['lnZ_end'],d['lnZ_source'],ratio(d['Provision'],d['Loans'])])
    return main,robust

def fingerprint(rows):
    norm=lambda x:format(x,'.12g') if isinstance(x,(int,float)) else x if x not in ('',None) else None
    return hashlib.sha256(json.dumps([[norm(x) for x in row] for row in rows],ensure_ascii=False,separators=(',',':')).encode()).hexdigest()

def main():
    ap=argparse.ArgumentParser()
    ap.add_argument('--root',type=Path,default=Path('outputs'))
    ap.add_argument('--out',type=Path,default=Path('final/DATA_FINAL_19_NGAN_HANG.xlsx'))
    args=ap.parse_args()
    root=args.root/'02_Ghep_du_lieu_goc'
    raw=read(root/'panel_raw_19.csv')
    data=calculate(sorted(raw,key=key))
    assert len(raw)==len(data)==228
    assert len({b for b,y in data})==19
    assert all(b!='SHBVN' for b,y in data) and any(b=='SHB' for b,y in data)
    rows,rob=model_rows(data)
    branch=read(root/'branch_long_19.csv')
    regs=[[r['Bank_ID'],int(r['Year']),r['Region'],num(r['Count']),num(r['Weight'],True),num(r['Total']),r['Source'],r['URL_source']] for r in sorted(branch,key=lambda r:(*key(r),r['Region']))]
    assert len(regs)==len({(r[0],r[1],r[2]) for r in regs})
    counts={h:sum(r[j] is not None for r in rows) for j,h in enumerate(HEAD)}
    rc={h:sum(r[j] is not None for r in rob) for j,h in enumerate(ROB)}
    complete=[r for r in rows if all(r[i] is not None for i in (2,5,6,7,8))]
    aud={key(r):r for r in read(args.root/'04_Kiem_toan/panel_19.csv')}
    lag_ok=sum(aud.get((r[0],r[1]-1),{}).get('Branch_complete')=='1' for r in complete)
    ocb=[d for (b,y),d in data.items() if b=='OCB' and 2013<=y<=2023]
    bad=sum(d['LLP_original'] not in ('',None) and ratio(d['Loans'],d['Assets']) is not None and abs(num(d['LLP_original'],True)-ratio(d['Loans'],d['Assets']))<.00005 and abs(num(d['LLP_original'],True)-ratio(d['Provision'],d['Assets']))>.001 for d in ocb)
    print('OCB: số dòng LLP gốc khớp dư nợ/tài sản thay vì dự phòng/tài sản:',bad)
    dictrows=[
      ['Bank_ID, Year','Khóa dữ liệu','Một dòng = một ngân hàng – năm; 19 ngân hàng, 2013–2024, 228 dòng mục tiêu; loại SHBVN, giữ SHB.',len(rows)],
      ['lnZ','Phụ thuộc chính (H1, H3)','ln[(ROA_t + CAP_t)/SD(ROA_t−2, ROA_t−1, ROA_t)]. ROA = LNST/tài sản bình quân; CAP = vốn chủ/tài sản cuối kỳ. SD mẫu, 3 năm liên tiếp.',counts['lnZ']],
      ['FloodExposure_lag1','Độc lập (H1–H4)','Tổng tỷ trọng mạng lưới tại vùng × chỉ số mưa cực đoan của vùng, cùng năm t−1. Chưa có dữ liệu khí hậu.',0],
      ['DroughtExposure_lag1','Độc lập (H1–H4)','Tổng tỷ trọng mạng lưới tại vùng × tần suất SPEI-3 < −1 của vùng, cùng năm t−1. Chưa có dữ liệu khí hậu.',0],
      ['LLP_TA_proxy','Trung gian (H2, H3)','Khoản dự phòng tín dụng sẵn có/tổng tài sản cuối kỳ; mục tiêu là số dư dự phòng cho vay (LLR), không phải chi phí trong kỳ. Chưa xác minh toàn bộ tử số.',counts['LLP_TA_proxy']],
      ['SIZE','Kiểm soát ngân hàng','ln(tổng tài sản); giả định đơn vị tỷ đồng như bản 16.',counts['SIZE']],
      ['LDR','Kiểm soát ngân hàng','Dư nợ cho vay khách hàng/tiền gửi khách hàng.',counts['LDR']],
      ['CG','Kiểm soát ngân hàng','Dư nợ năm t / dư nợ năm t−1 − 1.',counts['CG']],
      ['NPL','Phân tích mở rộng (H4)','Tỷ lệ nợ xấu có sẵn trong nguồn; giữ tỷ lệ hợp lệ trong [0,1], chưa xác minh BCTC.',counts['NPL']],
      ['GDPG, CPI','Kiểm soát vĩ mô dự phòng','GDPG và CPI quốc gia hằng năm; không ước lượng hệ số riêng cùng đầy đủ FE năm vì đồng tuyến tính.',str(counts['GDPG'])+' mỗi biến'],
      ['lnZ_end, lnZ_source','Kiểm định độ vững','SD trượt 3 năm từ ROA cuối kỳ hoặc ROA có sẵn hợp lệ; CAP tính lại. ROA nguồn SSB 2013–2020 bị loại do sai mẫu số. Không dùng Z gốc.',str(rc['lnZ_end'])+' / '+str(rc['lnZ_source'])],
      ['LLP_Loans_proxy','Kiểm định độ vững','Khoản dự phòng sẵn có / dư nợ tín dụng.',rc['LLP_Loans_proxy']],
      ['Theo_vung','Ghép khí hậu','Count: số điểm giao dịch; Weight: tỷ trọng; Total: tổng điểm; Region: tên vùng gốc. Chưa đồng nhất phạm vi Đông Bắc Bộ và Trung du và miền núi phía Bắc; HCM giữ riêng.',len(regs)],
      ['Quy ước lưu trữ','Dữ liệu định lượng','Tỷ lệ lưu dạng thập phân (0,02 = 2%); lnZ/SIZE là log tự nhiên. Ô trống là thiếu, không thay bằng 0; chưa winsorize.',None],
      ['Mẫu tài chính','Số dòng khả dụng',f'{len(complete)} dòng đủ lnZ, LLP_TA_proxy, SIZE, LDR, CG; {lag_ok} dòng đủ thêm mạng lưới t−1 về số học. Chưa ghép khí hậu, chưa phải mẫu hồi quy cuối cùng.',len(complete)],
      ['Phạm vi năm','Giới hạn dữ liệu','ROA bình quân từ 2014, lnZ chính từ 2016; năm 2024 chỉ VPB đủ tài chính, BID có tài sản/SIZE; 17 ngân hàng còn thiếu tài chính.',None],
      ['Sửa LLP gốc','Đối chiếu nội bộ',f'{bad} dòng OCB 2013–2023 có LLP gốc bằng dư nợ/tài sản, không phải dự phòng/tài sản; đã dùng phép chia đúng từ đầu vào hiện có.',bad],
      ['Giả định nguồn','Chưa đối chiếu BCTC','VPB 2024 ×1000 theo SIZE/CG gốc; BID 2024 bỏ dấu phân nhóm hàng nghìn. Hiệu chỉnh có nguồn tại Nhat_ky_hieu_chinh trong workbook tài chính đầy đủ. Giữ các số còn lại; chưa rà từng BCTC.',None],
      ['Hiệu chỉnh VPB 2015','BCTC hợp nhất kiểm toán',"https://www.vpbank.com.vn/-/media/vpbank-latest/5nha-dau-tu/dai-hoi-co-dong/nam-2016/thong-tin-dai-hoi-dong-co-dong-thuong-nien-vpbank-2016/bao-cao-thuong-nien-nam-2015.pdf (trang 60–61; số liệu triệu đồng quy đổi tỷ đồng).",None],
      ['Điều chỉnh thuyết minh','Điều kiện diễn giải','Mẫu số dự phòng chuyển sang tổng tài sản. Nếu tử số là số dư dự phòng, diễn giải kênh dự phòng tồn lượng, không gọi là chi phí phát sinh. Kết quả trung gian chỉ gợi ý cơ chế.',None],
      ['Mô hình chính','Đặc tả','lnZ ~ FloodExposure_lag1 + DroughtExposure_lag1 + SIZE + LDR + CG + FE ngân hàng + FE năm; thêm LLP_TA_proxy khi kiểm định kênh trung gian.',None],
      ['Nguồn tài chính / chi nhánh','Nguồn nội bộ','data/raw/finance.xlsx (Sheet2 ưu tiên, Tổng hợp bổ sung 2024); data/raw/branches.xlsx; bảng ghép thô do pipeline tạo.',None],
      ['Nguồn GDPG','Nguồn tham chiếu','https://data.worldbank.org/indicator/NY.GDP.MKTP.KD.ZG?locations=VN',None],
      ['Nguồn CPI','Nguồn tham chiếu','https://fred.stlouisfed.org/data/FPCPITOTLZGVNM',None],
      ['Căn cứ đề tài','Thuyết minh SV-01','Mục B5, phương pháp đo lường biến và mô hình nghiên cứu; điều chỉnh mẫu số dự phòng theo thống nhất mới.',None]]
    wb=Workbook()
    write_sheet(wb,'Data_final',HEAD,rows,{h:PCT for h in ('LLP_TA_proxy','LDR','CG','NPL','GDPG','CPI')}|{'lnZ':DEC,'SIZE':DEC},first=True)
    write_sheet(wb,'Do_vung',ROB,rob,{'lnZ_end':DEC,'lnZ_source':DEC,'LLP_Loans_proxy':PCT})
    write_sheet(wb,'Theo_vung',REG,regs,{'Weight':PCT},{'Region':38,'URL_source':70})
    ws=write_sheet(wb,'Tu_dien',['Biến / nội dung','Vai trò','Định nghĩa / lưu ý','Số dòng có dữ liệu'],dictrows,widths={'Biến / nội dung':30,'Vai trò':35,'Định nghĩa / lưu ý':105,'Số dòng có dữ liệu':23})
    from openpyxl.styles import Alignment
    for row in ws.iter_rows(min_row=2):
        row[2].alignment=Alignment(vertical='center',wrap_text=True)
        ws.row_dimensions[row[0].row].height=48
    args.out.parent.mkdir(parents=True,exist_ok=True)
    verified_save(wb,args.out,{'Data_final':len(rows),'Do_vung':len(rob),'Theo_vung':len(regs),'Tu_dien':len(dictrows)})
    # Kiểm tra công thức từ đầu vào, không chỉ kiểm số dòng.
    for r in rows:
        d=data[(r[0],r[1])]
        assert r[5]==ratio(d['Provision'],d['Assets'])
        assert r[3] is None and r[4] is None
    print('FINAL_COUNTS',json.dumps({'columns':counts,'robust':rc,'finance_complete':len(complete),'finance_with_lag_branch':lag_ok,'region_rows':len(regs),'OCB_wrong_formula':bad},ensure_ascii=False))
    chk=load_workbook(args.out,read_only=True,data_only=True)
    for n in ('Data_final','Do_vung','Theo_vung'):
        print('FINAL_SHA12',n,fingerprint(chk[n].iter_rows(values_only=True)))
    chk.close()

if __name__=='__main__':main()
