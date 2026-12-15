# Rủi ro khí hậu và sự ổn định của các ngân hàng thương mại Việt Nam

## 1. Phạm vi nghiên cứu

Nghiên cứu xem xét mối liên hệ giữa các cú sốc thời tiết cực đoan và sự ổn định tài chính của ngân hàng thương mại Việt Nam trong giai đoạn 2013–2024. Công việc hiện tại tập trung vào chất lượng dữ liệu tài chính và khả năng liên kết với mạng lưới chi nhánh, trước khi đưa dữ liệu khí hậu vào mô hình.

Hai bảng nguồn có chung 23 ngân hàng. Phạm vi xử lý hiện tại gồm 20 ngân hàng, không bao gồm VietCapital Bank (BVB), PG Bank (PGB) và BaoVietBank (BAOVIETBANK). Dữ liệu gốc của 23 ngân hàng được bảo toàn để truy xuất lịch sử.

## 2. Phương pháp kiểm toán

Dữ liệu tài chính được lấy từ Sheet2; trang Tổng hợp bổ sung hai dòng năm 2024 chưa xuất hiện trong Sheet2. Sheet1 được kiểm tra trùng khóa nhưng không dùng để nhân thêm quan sát. Dữ liệu chi nhánh lấy từ trang CHI NHÁNH (CHÍNH).

Mỗi ngân hàng được định danh bằng Bank_ID, ưu tiên mã chứng khoán. Agribank, BaoVietBank, Indovina Bank và Shinhan Bank Việt Nam sử dụng mã nội bộ. SHB và SHBVN là hai đơn vị riêng biệt. Cặp Bank_ID–Year là khóa của bảng tài chính; bảng chi nhánh có thêm chiều vùng địa lý. Việc ghép nối không được làm tăng số dòng tài chính theo số vùng.

Các chỉ tiêu ROA, CAP, LDR, CG và SIZE được tính đối chiếu từ BCTC. ROA tạm tính bằng lợi nhuận sau thuế chia tài sản cuối kỳ. LLP_candidate là dự phòng ghi nhận trong nguồn chia dư nợ; cần xác nhận tử số là chi phí dự phòng phát sinh trong kỳ. NPL gốc được lưu lại, chưa xác minh từ nợ nhóm 3–5.

Z-score tại năm t bằng tổng ROA và tỷ lệ vốn chủ sở hữu trên tài sản năm t, chia cho độ lệch chuẩn mẫu của ROA ba năm liên tiếp t−2, t−1, t. Biến lnZ-score là logarit tự nhiên của Z-score dương. Dữ liệu thiếu, độ lệch chuẩn bằng 0 hoặc Z-score không dương không được thay thế bằng 0. ROA 2011–2012 chưa có trong nguồn nên không tính được lnZ-score 2013–2014.

GDPG và CPI được đối chiếu với chuỗi World Development Indicators của World Bank, CPI sử dụng bản công bố qua FRED. GDPG lưu theo mức làm tròn hai chữ số phần trăm. Các tỷ lệ trong CSV ở dạng thập phân; chênh lệch vĩ mô tính theo điểm phần trăm. Với hiệu ứng cố định năm đầy đủ, hai biến vĩ mô quốc gia không được nhận diện riêng.

## 3. Kết quả thực nghiệm của bước kiểm toán

| Chỉ tiêu | 23 ngân hàng | 20 ngân hàng |
|---|---:|---:|
| Quan sát tối đa | 276 | 240 |
| Có dòng tài chính | 255 | 222 |
| Có dòng chi nhánh | 274 | 238 |
| Khớp khóa hai nguồn | 253 | 220 |
| Khớp và đủ dữ liệu 8 vùng | 225 | 220 |
| Tính được lnZ-score | 207 | 180 |
| Có lnZ-score và đủ dữ liệu chi nhánh | 184 | 180 |

Bảng trên là mốc kiểm toán ngày 13/12/2026, không phải kết quả động. Kết quả cập nhật của mẫu 20 ngân hàng nằm trong artifact của mỗi lần chạy GitHub Actions.


## 4. Quy trình và sản phẩm đầu ra

Quy trình được tổ chức thành năm giai đoạn thực thi và một giai đoạn chưa thực hiện. Mỗi giai đoạn có thư mục kết quả, README giải thích và bảng dữ liệu riêng. Chương trình điều phối là [scripts/pipeline_stages.py](scripts/pipeline_stages.py); engine kiểm toán và chương trình theo dõi trước đó vẫn được sử dụng để bảo toàn phương pháp.

| Giai đoạn | Sản phẩm chính | Mục đích |
|---|---|---|
| 01_Chuan_hoa | bank_id.csv, finance_*.csv, branches_standardized.csv | Thống nhất Bank_ID và Year, giữ dữ liệu nguồn và công thức |
| 02_Ghep_du_lieu_goc | panel_raw_20.csv, region_dictionary.csv, source_selection.csv | Ghép nguồn thô trên lưới 240 khóa; chưa tính lại |
| 03_Khuyet_tat | data_defects_20.csv, defect_summary.csv, missing_by_field.csv, outlier_candidates.csv | Kiểm tra thiếu, trùng, kiểu số, miền giá trị, khác biệt nguồn và ngoại lệ ứng viên |
| 04_Kiem_toan | panel_20.csv, audit_log_20.csv, audit_summary_20.csv, macro.csv | Kiểm toán số học và phương pháp đo lường; chưa xác minh toàn bộ BCTC |
| 05_Theo_doi | Theo_doi_xu_ly_20_ngan_hang.xlsx, tasks_20.csv | Quản lý hồ sơ xác minh và liên kết đến nguồn |
| 06_Tien_xu_ly | README.md | Chưa thực hiện; không xuất dữ liệu hồi quy |

Bảng ghép thô lưu GDPG/CPI gốc và tham chiếu riêng. Dữ liệu chi nhánh ở dạng rộng theo tên vùng nguyên văn và bảng dài riêng biệt; các tên vùng chưa được xác minh không tự đồng nhất. Bước 04 sử dụng engine kiểm toán hiện hữu đọc lại workbook nguồn và kiểm tra sự tương ứng của khóa, dòng nguồn và giá trị lõi với bước 02. Bước 03 chỉ ghi nhận khuyết tật và ứng viên ngoại lệ, không thay đổi dữ liệu.

Các kết quả dành riêng cho mẫu 20 ngân hàng, ngoại trừ bảng macro đối chiếu vĩ mô chung và nhật ký các dòng ngoài phạm vi ở bước 01. Workbook nguồn 23 ngân hàng vẫn được bảo toàn. Không ghép dữ liệu khí hậu, không tự sửa hoặc điền khuyết và không hồi quy.

## 5. Khả năng tái lập và hồ sơ xác minh

GitHub Actions chạy từng giai đoạn theo thứ tự và xuất artifact bank-audit-results. File 00_DOC_TRUOC.md là bản tổng quan lần chạy. Workbook theo dõi có liên kết nội bộ đến bản sao dữ liệu nguồn; các URL BCTC là nguồn tra cứu, chưa được xác minh đến từng trang. Các trường đã xác minh không tự động ghi đè số liệu. Bản theo dõi đã điền có thể đặt tại audit/review.xlsx để giữ tiến độ (xem [audit/README.md](audit/README.md)).

Hai workbook được đặt tại data/raw/finance.xlsx và data/raw/branches.xlsx, chuỗi tham chiếu tại data/reference/macro.csv.

```bash
python -m pip install -r requirements.txt
python scripts/pipeline_stages.py all
```

Kết quả phân giai đoạn nằm tại outputs/; work/audit/ chứa đầu ra trung gian của engine. Các giai đoạn có thể chạy riêng bằng tên standardize, merge, quality, audit, tracker và index, theo đúng thứ tự. [GitHub Actions](https://github.com/Kiwischan17/Bank-climate-research/actions) lưu kết quả từng lần chạy.

## 6. Bộ kết quả gọn dành cho nhóm

Mỗi lần chạy tạo một artifact có tên **Bank-20-<số lần chạy>-<mã lần chạy>**, gồm đúng ba file:

| File | Vai trò |
|---|---|
| 01_Du_lieu_20_ngan_hang.xlsx | Workbook chính: tổng quan, mã NH, ghép thô, khuyết tật, panel kiểm toán 240 dòng có số lượng và tỷ trọng theo tên vùng, nhật ký kiểm toán, bảng dài theo vùng, từ điển cột. |
| 02_Theo_doi_xac_minh.xlsx | Hồ sơ nhóm điền kết quả xác minh; giữ liên kết và Task_ID của phiên bản trước. |
| 03_Chi_tiet_ky_thuat.zip | CSV và README chi tiết theo các bước 01–06; chỉ mở khi cần truy xuất hoặc lập trình. |

Bản trình bày do [scripts/compact_outputs.py](scripts/compact_outputs.py) tạo từ đầu ra của pipeline, không thay đổi phương pháp, dữ liệu gốc hay giá trị kiểm toán. Bảng chính giữ một dòng ngân hàng–năm; bảng vùng giữ các dòng thực có, chỉ tiêu tài chính lặp để tham chiếu, không dùng các dòng vùng như quan sát hồi quy độc lập. Tên vùng được ghi nguyên văn; Đông Bắc Bộ và Trung du và miền núi phía Bắc chưa được đồng nhất. Chênh lệch số học giữa hai trang nguồn chưa được phân loại; không xem đó là số lỗi.

Chạy cục bộ sau pipeline: `python scripts/compact_outputs.py`. File chính nằm trong delivery/. Các tên artifact cũ ở mục trước chỉ là lịch sử.

## Bản làm việc hiện hành (4 file, thay cho bản gọn trước)
Artifact tên Bank-20-4files-<số lần chạy>-<mã lần chạy> chứa đúng 01_Ghep_du_lieu.xlsx, 02_Kiem_tra.xlsx, 03_Chi_tiet_tung_buoc.xlsx và 04_NOTE.md. Bảng trơn TNR 13, tiêu đề một hàng. Giá trị số chưa xác minh để trống hoặc giữ ứng viên có nhãn, không thay bằng 0. NOTE nêu chi tiết các vấn đề, phân nhóm chênh nguồn theo dấu hiệu số học và câu chốt hướng xử lý. Chỉ file 02 dùng nhập tiến độ theo Task_ID; lưu tại audit/review.xlsx để giữ tiến độ lần sau. Chạy cục bộ sau pipeline: `python scripts/plain_delivery.py`. Không tự áp dụng số liệu đã xác minh hay chạy mô hình khi chưa đủ dữ liệu khí hậu.

### Sửa trích xuất công thức Excel
Khôi phục công thức dùng chung theo tọa độ ô chủ/ô đích, giữ nguyên giá trị lưu trong nguồn. Hồ sơ công thức tại `03_Chi_tiet_tung_buoc.xlsx` → `01_Cong_thuc_goc`; bỏ hai cột công thức khỏi `04_Panel_day_du`, vẫn giữ toàn bộ chỉ tiêu gốc/tính lại. Kiểm tra không còn công thức trống `=` hoặc ô Excel kiểu lỗi/công thức hoạt động. Không thay đổi công thức tính các biến ứng viên.

### Phương án chỉ dùng dữ liệu sẵn có
`Panel_20` mới dùng ROA tài sản bình quân, lnZ trượt 3 năm, LLP đại diện, NPL gốc và các tỷ lệ tính lại; `Panel_kiem_toan_cu` giữ kết quả cũ. Không tra BCTC. NOTE ghi giả định đơn vị 2024, số dòng thiếu và phạm vi chưa xác minh. So sánh tại `So_sanh_Goc_Tinh_lai`.

## DATA FINAL gửi GVHD (phương án đã chốt)

Mã tạo bảng: [scripts/build_final.py](scripts/build_final.py). Sử dụng lại [scripts/finance_available.py](scripts/finance_available.py) và dữ liệu đã ghép, không thay đổi workbook nguồn. Biến trung gian chính `LLP_TA_proxy = Provision / Assets` được tính lại cho toàn mẫu (bao gồm OCB); `LLP_Loans_proxy` chỉ kiểm định độ vững. Chưa xác định tử số là chi phí hay số dư nên giữ nhãn proxy. Không tự điền thiếu hoặc rà soát BCTC; chưa có phơi nhiễm khí hậu. ROA bình quân, CAP cuối kỳ, SD mẫu trượt 3 năm; lnZ là log tự nhiên của Z dương. GDPG và CPI giữ để tham khảo, không đưa cùng đầy đủ FE năm.

### Tái lập trên máy GVHD

Cần Python 3.11, hai workbook nguồn tại `data/raw/finance.xlsx`, `data/raw/branches.xlsx`, chuỗi vĩ mô `data/reference/macro.csv`. Gói MA_NGUON_GVHD.zip chỉ chứa mã, kiểm thử và tài liệu, không chứa dữ liệu gốc; nếu gửi riêng gói mã, cần cung cấp thêm các tệp đầu vào được phép chia sẻ.

```bash
python -m pip install -r requirements.txt
python -m unittest discover -s tests -v
python scripts/pipeline_stages.py all
python scripts/build_final.py
```

Đầu ra `final/DATA_FINAL_20_NGAN_HANG.xlsx`: Data_final, Do_vung, Theo_vung, Tu_dien. Actions xuất thêm gói mã tại artifact Bank-20-final-…; các bảng kiểm toán 4 file vẫn ở artifact riêng. Nhật ký FINAL_COUNTS và FINAL_SHA12 ghi số dòng và mã băm giá trị làm tròn 12 chữ số có nghĩa để đối chiếu kết quả, không phải mã băm toàn workbook. Chưa có mẫu hồi quy hoàn chỉnh; cần ghép khí hậu và thống nhất địa lý.

## Bản 18 – Hồ sơ tài chính đầy đủ

Bổ sung [scripts/build_finance_full.py](scripts/build_finance_full.py), không thay đổi công thức v17. Artifact Bank-20-final gồm DATA_FINAL_20_NGAN_HANG.xlsx, DATA_TAI_CHINH_DAY_DU_20_NGAN_HANG.xlsx, NOTE_TAI_CHINH_DAY_DU.md và MA_NGUON_GVHD.zip. Workbook mở rộng gồm 4 sheet: Bien_mo_hinh, Tai_chinh_day_du (24 chỉ tiêu: 6 tài chính + 2 vĩ mô + 3 độ vững + 6 thành phần + 7 đầu vào), Goc_tham_chieu và Tu_dien. Giữ 240 khóa ngân hàng–năm; không điền thiếu. Chạy thêm `python scripts/build_finance_full.py` ngay sau `python scripts/build_final.py`. Kiểm tra tự động từng giá trị mô hình và độ vững với bản final, kiểm số dòng, số cột, ô lỗi và ghi FULL_SHA12. Gói mã nguồn không chứa các workbook nguồn; xem hướng dẫn tái lập phía trên.

## Cập nhật mẫu 19 ngân hàng (quyết định của nhóm)

Từ phiên bản 19, loại mã SHBVN khỏi mẫu phân tích, giữ mã SHB. Các mã loại: BVB, PGB, BAOVIETBANK, SHBVN. Dữ liệu nguồn 23 ngân hàng không bị sửa/xóa. Mẫu mục tiêu 19 × 12 = 228 khóa ngân hàng–năm, 2013–2024. Giữ toàn bộ phương pháp tính v18, hiệu chỉnh có căn cứ VPB 2015 như mục dưới; không tự sửa MBB 2022–2023, VCB 2023 hoặc xác nhận bản chất Provision. Các phiên bản 20 ngân hàng nêu trên là lịch sử. Pipeline hiện xuất artifact Bank-19-final và Bank-19-4files, với DATA_FINAL_19_NGAN_HANG.xlsx, DATA_TAI_CHINH_DAY_DU_19_NGAN_HANG.xlsx, NOTE_TAI_CHINH_DAY_DU.md, MA_NGUON_GVHD.zip. Chưa ghép khí hậu; kết quả không phải mẫu hồi quy hoàn chỉnh. Chạy lại cùng lệnh tái lập như trên.

### Hiệu chỉnh VPB 2015
BCTC hợp nhất kiểm toán trong [Báo cáo thường niên VPBank 2015](https://www.vpbank.com.vn/-/media/vpbank-latest/5nha-dau-tu/dai-hoi-co-dong/nam-2016/thong-tin-dai-hoi-dong-co-dong-thuong-nien-vpbank-2016/bao-cao-thuong-nien-nam-2015.pdf), trang 60–61: tổng tài sản 193.876.428, vốn chủ sở hữu 13.388.922, tổng nợ phải trả 180.487.506 triệu đồng. Quy đổi tỷ đồng và áp dụng trong `finance_available.calculate` trước khi tính ROA, CAP, LLP, SIZE, SD, lnZ; giữ nguyên raw và hồ sơ kiểm toán. Không hiệu chỉnh các khoản mục khác hoặc ngân hàng khác nếu chưa xác minh. SHBVN loại, SHB giữ. Các đầu ra audit cũ là hồ sơ đối chiếu, không phải bảng final.

## Phiên bản chốt mẫu 19 – hiệu chỉnh trọng yếu

`scripts/verified_corrections.py` ghi 11 ngân hàng–năm có hiệu chỉnh dựa trên BCTC/BCTN đối chiếu, gồm VPB 2015 đã xử lý ở v20; HDB 2014–2015/2020; MBB 2014/2022–2023; STB 2014–2016; VCB 2023. ROA nguồn SSB 2013–2020 thực chất là LNST/vốn chủ nên không đưa vào phương án độ vững nguồn; ROA chính vẫn tính từ LNST và tài sản bình quân. Tử số dự phòng hướng đến **số dư dự phòng rủi ro cho vay khách hàng**, không phải chi phí trong kỳ; giữ tên LLP_TA_proxy để tương thích, chưa xác minh toàn bộ nguồn. Workbook tài chính đầy đủ có sheet Nhat_ky_hieu_chinh chứa giá trị trước/sau, địa chỉ và nguồn. Kiểm tra tự động cân đối trên dữ liệu hiệu chỉnh, không xóa/sửa nguồn gốc. Giữ mẫu 19 ngân hàng, 228 khóa, chấp nhận thiếu 2024 và chưa ghép khí hậu. Các NOTE kiểm toán cũ là lịch sử; sử dụng NOTE của artifact final mới nhất.
